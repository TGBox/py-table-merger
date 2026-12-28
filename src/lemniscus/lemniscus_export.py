"""Lemniscus-Export: überführt den kompletten CSV-Export einer Kundeninstanz in das
Importformat der Kundenvorlage "akten-vorlage.xlsx" (Blätter Akten, Notizen, Termine)
plus ein zusätzliches Blatt "Versicherung" (Krankenkasse/Versichertennummer).

Verknüpfung der Blätter über "Nummer" bzw. "Akte Nummer" (laufende Nr., keine Datenbank-IDs).
Die Logik ist GUI-frei; Helfer (Einlesen, Datums-/Ja-Nein-Umwandlung, Nummerierung)
kommen aus dem Patientenakte-Export.
"""
import datetime
import json
import os
import re
from dataclasses import dataclass, field

import pandas as pd
import xlsxwriter

import src.table_io as table_io
from src.lemniscus.protocol import (
    ADJUSTED, ERROR, SHEET_REVIEW, SKIPPED, Protocol, Source, protocol_path, write_protocol,
)
from src.patient_record import patient_record_export as pr

# --------------------------------------------------------------------------- #
# Vorlage (Spalten, Breiten und Formate exakt wie in akten-vorlage.xlsx)
# --------------------------------------------------------------------------- #
SHEET_FILES = "Akten"
SHEET_NOTES = "Notizen"
SHEET_EVENTS = "Termine"
SHEET_INSURANCE = "Versicherung"  # Zusatzblatt (nicht Teil der Vorlage)

FILE_COLUMNS = [
    "Nummer", "Vorname", "Nachname", "Akten-Typ", "Titel", "Geburtsdatum", "Geschlecht", "Beruf",
    "Firmenbezeichnung", "Firmenkontakt", "Diagnose", "Straße", "PLZ", "Stadt", "Land",
    "Telefon Privat", "Telefon Büro", "Telefon Mobil", "Fax", "Email", "Anmerkungen", "LKF",
    "Aktiv", "Status", "Rechnung Anrede", "Rechnung Vorname", "Rechnung Nachname",
    "Rechnung Titel", "Rechnung Firma", "Rechnung Zusatz", "Rechnung Straße", "Rechnung PLZ",
    "Rechnung Stadt", "Rechnung Land", "Rechnung Geburtsdatum", "Rechnung Email",
]
NOTE_COLUMNS = ["Akte Nummer", "Titel", "Zeitpunkt", "Text"]
EVENT_COLUMNS = [
    "Akte Nummer", "Terminbezeichnung", "Beginn", "Dauer", "Diagnose", "Raum",
    "Wahrgenommen", "Fertig bearbeitet", "Anmerkungen",
]
INSURANCE_COLUMNS = [
    "Akte Nummer", "Nachname", "Vorname", "Geburtsdatum", "Krankenkasse", "IK Krankenkasse",
    "Versichertennummer", "Versichertenstatus", "Privatversichert", "Zuzahlungsbefreit",
    "Zuzahlungsbefreit bis",
]

# Spaltenbreiten aus der Vorlage (Excel-XML-Werte; fehlende = Excel-Standard)
FILE_WIDTHS = {
    "A": 8.83, "D": 11.66, "E": 14.33, "F": 14.33, "I": 19.5, "J": 14.5, "K": 19.66, "L": 19.66,
    "O": 8.83, "P": 13.5, "Q": 13.16, "R": 14.0, "U": 16.66, "V": 16.66, "W": 11.5, "X": 10.33,
    "Y": 19.0, "Z": 18.83, "AA": 21.0, "AB": 16.0, "AC": 16.66, "AD": 17.33, "AE": 17.33,
    "AF": 15.5, "AG": 15.5, "AH": 15.33, "AI": 24.16, "AJ": 15.83,
}
NOTE_WIDTHS = {"A": 15.33, "C": 19.0, "D": 66.5}
EVENT_WIDTHS = {"A": 15.5, "B": 19.33, "C": 19.0, "E": 18.33, "F": 7.33, "G": 16.0, "H": 16.33, "I": 29.33}
INSURANCE_WIDTHS = {"A": 15.33, "B": 18.0, "C": 18.0, "D": 14.33, "E": 30.0, "F": 16.0, "G": 20.0,
                    "H": 18.0, "I": 16.0, "J": 18.0, "K": 22.0}
# xlsxwriter schlägt auf die angegebene Breite ein Zeichen-Polster (5 px / 7 px) auf
_WIDTH_PADDING = 5 / 7

# Spalten mit besonderem Zahlenformat
DATE_COLUMNS = {"Geburtsdatum", "Rechnung Geburtsdatum", "Zuzahlungsbefreit bis"}  # dd.mm.yyyy
DATETIME_COLUMNS = {"Zeitpunkt", "Beginn"}                                          # dd.mm.yyyy hh:mm
TEXT_FORMAT_COLUMNS = {(SHEET_NOTES, "Text")}                                       # Zellformat "@"
# In der Vorlage blau hinterlegte Kopfzellen – vermutlich die Pflichtfelder des Imports
HEADER_FILL = "#88BEF9"
REQUIRED_COLUMNS = {
    SHEET_FILES: ["Nummer", "Vorname", "Nachname"],
    SHEET_NOTES: ["Titel"],
    SHEET_EVENTS: ["Terminbezeichnung", "Beginn", "Dauer"],
}
FILLED_HEADERS = {(sheet, col) for sheet, cols in REQUIRED_COLUMNS.items() for col in cols}

# Importregeln aus den Zellkommentaren der Vorlage
MAX_DIAGNOSIS_LEN = 250
FORBIDDEN_DIAGNOSIS_CHARS = "<>"
MIN_DURATION, MAX_DURATION = 10, 840  # Minuten
MAX_ROOM = 8  # Räume 1..8, je Raum und Zeitpunkt nur ein Termin
# Nicht in der Vorlage, aber von der Lemniscus-Importprüfung gemeldet
MAX_PHONE_LEN = 30
MAX_EVENT_TITLE_LEN = 50
MAX_PHONE_DIGITS = 15  # längste internationale Rufnummer (E.164)
MAX_ROWS_IN_HINT = 10  # mehr Zeilennummern passen nicht sinnvoll in die Meldung

# Feste Werte
FILE_TYPE = "Patient"
COUNTRY = "DE"
ACTIVE_STATUS = "Aktiv"
DEFAULT_EVENT_TITLE = "Termin"
GENDER_BY_SALUTATION = {"herr": "m", "frau": "w"}

PHONE_COLUMNS = (("p_tel", "Telefon Privat"), ("p_telge", "Telefon Büro"), ("p_handy", "Telefon Mobil"))

NOTE_TITLE_EVENT_DOC = "Termindokumentation"
NOTE_TITLE_FINDING = "Befund"
NOTE_TITLE_REPORT = "Therapiebericht"


@dataclass(frozen=True)
class _Profile:
    title: str
    file_prefix: str


# Anzeigename + Dateiname-Vorschlag für die Oberfläche
PROFILE = _Profile(title="Lemniscus Export", file_prefix="Lemniscus_Export")


@dataclass(frozen=True)
class Variant:
    """Umgang mit Terminen, für die weder der eigene noch ein Ausweichraum frei ist."""
    title: str
    file_suffix: str
    description: str
    use_foreign_rooms: bool


VARIANT_MOVE = Variant(
    "Variante A", "_Variante_A_anderer_Raum",
    "Überschneidende Termine liegen im freien Raum eines anderen Therapeuten; der richtige Therapeut "
    "steht in den Anmerkungen des Termins.", True)
VARIANT_DROP = Variant(
    "Variante B", "_Variante_B_Termine_weggelassen",
    "Überschneidende Termine sind nicht in der Lemniscus-Datei und stehen nur im Protokoll.", False)
VARIANTS = [VARIANT_MOVE, VARIANT_DROP]


def variant_path(out_path: str, variant: Variant) -> str:
    """"Export.xlsx" -> "Export_Variante_A_anderer_Raum.xlsx"."""
    root, ext = os.path.splitext(out_path)
    return f"{root}{variant.file_suffix}{ext}"


@dataclass
class ExportedFile:
    variant: Variant
    path: str
    sheet_counts: dict
    review_count: int
    affected_events: int


@dataclass
class LemniscusResult:
    out_path: str
    sheet_counts: dict = field(default_factory=dict)
    missing_tables: list = field(default_factory=list)
    skipped_events: int = 0            # Termine ohne (bekannten) Patienten
    missing_required: dict = field(default_factory=dict)  # Blatt -> {Pflichtspalte: Anzahl leerer Zeilen}
    unparsed_recipients: list = field(default_factory=list)  # Akte-Nummern mit unklarem Rechnungsempfänger
    rule_violations: list = field(default_factory=list)  # [(Blatt, Beschreibung, [Excel-Zeilen])]
    protocol_path: str = ""            # Protokolldatei neben dem Export
    review_count: int = 0              # Einträge auf dem Blatt "Prüfliste"
    rooms: dict = field(default_factory=dict)  # Raum -> Therapeut(en)
    files: list = field(default_factory=list)  # [ExportedFile]; mehr als eine = Varianten

    @property
    def saved_paths(self) -> list:
        return [f.path for f in self.files] or [self.out_path]

    @property
    def hints(self) -> list:
        """Hinweise für die Erfolgsmeldung in der Oberfläche."""
        hints = []
        if len(self.files) > 1:
            for f in self.files:
                hints.append(f"{f.variant.title}: {f.variant.description} Betroffen: {f.affected_events} Termine, "
                             f"exportiert: {f.sheet_counts[SHEET_EVENTS]} Termine.")
            hints.append("Zu jeder Variante gehört ein eigenes Protokoll (Dateiname endet auf \u201e_Protokoll\u201c). "
                         "Zeilenangaben in dieser Meldung gelten für Variante A.")
        elif self.protocol_path:
            hints.append(f"Protokoll: {self.review_count} Einträge zur manuellen Prüfung in "
                         f"\u201e{os.path.basename(self.protocol_path)}\u201c (gleicher Ordner).")
        if self.rooms:
            hints.append("Raumzuordnung (auch im Protokoll, Blatt \u201eRäume\u201c): "
                         + "; ".join(f"Raum {room} = {name}" for room, name in self.rooms.items()))
        for sheet, cols in self.missing_required.items():
            for col, count in cols.items():
                hints.append(f"{sheet}: {count} Zeile(n) ohne Pflichtfeld \u201e{col}\u201c \u2013 "
                             "werden beim Import ggf. abgelehnt.")
        for sheet, problem, rows in self.rule_violations:
            shown = ", ".join(map(str, rows[:MAX_ROWS_IN_HINT]))
            more = f" und {len(rows) - MAX_ROWS_IN_HINT} weitere" if len(rows) > MAX_ROWS_IN_HINT else ""
            hints.append(f"{sheet}: {len(rows)}x {problem} \u2013 bitte vor dem Import korrigieren "
                         f"(Excel-Zeile {shown}{more}).")
        if self.skipped_events:
            hints.append(f"{self.skipped_events} Termine ohne bekannten Patienten wurden übersprungen.")
        if self.unparsed_recipients:
            hints.append("Rechnungsempfänger bitte prüfen (Adresse nicht erkannt) bei Akte Nr.: "
                         + ", ".join(map(str, self.unparsed_recipients)))
        return hints


# --------------------------------------------------------------------------- #
# Wert-Umwandlungen
# --------------------------------------------------------------------------- #
def _val(v):
    """Leere Werte (NaN/None/"") einheitlich zu None."""
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, str) and not v.strip():
        return None
    return v


def normalize_phone(value):
    """Deutsche Telefonnummer -> internationales Format wie in der Vorlage ("+49123456789").
    "0451 27798" -> "+4945127798", "0049 172 1" -> "+491721", "+49 (0)172 1" -> "+491721".
    Nicht erkennbare Angaben (z. B. mit Text) bleiben unverändert."""
    value = _val(value)
    if value is None:
        return None
    text = str(value).strip()
    compact = re.sub(r"[\s/\-().]", "", text.replace("(0)", ""))
    if not re.fullmatch(r"\+?\d{5,}", compact):
        return text
    if compact.startswith("+"):
        return compact
    if compact.startswith("00"):
        return "+" + compact[2:]
    if compact.startswith("0"):
        return "+49" + compact[1:]
    return compact  # ohne Vorwahl – nicht raten


def fit_phone(value) -> tuple:
    """(Telefonnummer, Rest): Lemniscus erlaubt höchstens 30 Zeichen. Bei längeren Angaben
    ("0451 123 (Tochter), 0172 456 nur abends") wird die erste erkennbare Nummer verwendet; der
    vollständige Text kommt als Rest zurück, damit nichts verloren geht."""
    phone = normalize_phone(value)
    if phone is None or len(phone) <= MAX_PHONE_LEN:
        return phone, None
    for match in re.finditer(r"(?<![\d+])(?:\+|0)[\d \t/\-().]{4,}\d", phone):
        number = normalize_phone(match.group())
        if re.fullmatch(rf"\+\d{{5,{MAX_PHONE_DIGITS}}}", number):
            return number, phone
    return None, phone


def to_datetime_value(value, with_time: bool):
    """ISO-Text -> datetime (für Excel). Ungültig/vor 1900 -> None."""
    value = _val(value)
    if value is None:
        return None
    ts = pd.to_datetime(value, errors="coerce", format="mixed")
    if pd.isna(ts) or ts.year < 1900:
        return None
    ts = ts.to_pydatetime().replace(second=0, microsecond=0)
    return ts if with_time else ts.replace(hour=0, minute=0)


def to_bool(value) -> bool:
    """1/t/true/ja -> True, alles andere (inkl. leer) -> False."""
    value = _val(value)
    return value is not None and str(value).strip().lower() in pr._YES


def street_with_number(street, number):
    street, number = _val(street), _val(number)
    if street is None:
        return None if number is None else str(number)
    if number is None or str(street).rstrip().endswith(str(number)):
        return str(street)
    return f"{street} {number}"


def diagnosis_text(rezept_row) -> str:
    """Diagnosetext der Verordnung, ersatzweise ICD-10-Code(s)."""
    text = _val(rezept_row.get("diagnose"))
    if text:
        return str(text)
    codes = [str(c) for c in (_val(rezept_row.get("icd10_1")), _val(rezept_row.get("icd10_2"))) if c]
    return ", ".join(codes) or None


def parse_recipient(value) -> dict:
    """Abweichender Rechnungsempfänger (Freitext oder JSON) -> Rechnung-Spalten der Vorlage.

    JSON  [{"anrede","name","strassepostfach","plz","ort"}]: Personen-Name "Nachname Vorname"
          (Schreibweise des PVS), anrede "Institution" -> Rechnung Firma.
    Text  "Vorname Nachname\\nStraße Nr\\nPLZ Ort[\\nZusatz…]".
    Gibt {} zurück, wenn nichts erkennbar ist; "_unklar": True markiert Best-Effort-Zuordnungen."""
    value = _val(value)
    if value is None:
        return {}
    text = str(value).strip()
    entry = None
    if text.startswith("[") or text.startswith("{"):
        try:
            data = json.loads(text)
            entry = data[0] if isinstance(data, list) and data else data
        except ValueError:
            entry = None
    out = {}
    if isinstance(entry, dict):
        name = _val(entry.get("name")) or _val(entry.get("vorname"))
        salutation = _val(entry.get("anrede"))
        if salutation in ("Herr", "Frau"):
            out["Rechnung Anrede"] = salutation
            parts = str(name or "").split()
            if len(parts) >= 2:
                out["Rechnung Nachname"], out["Rechnung Vorname"] = parts[0], " ".join(parts[1:])
            elif parts:
                out["Rechnung Nachname"] = parts[0]
        elif name:
            out["Rechnung Firma"] = str(name)
        out["Rechnung Straße"] = _val(entry.get("strassepostfach"))
        out["Rechnung PLZ"] = _val(entry.get("plz"))
        out["Rechnung Stadt"] = _val(entry.get("ort"))
    else:
        lines = [l.strip() for l in text.splitlines() if l.strip()]
        if not lines:
            return {}
        city_idx = next((i for i, l in enumerate(lines) if re.match(r"^\d{4,5}\s+\S", l)), None)
        name = lines[0]
        parts = name.split()
        if len(parts) >= 2:
            out["Rechnung Vorname"], out["Rechnung Nachname"] = " ".join(parts[:-1]), parts[-1]
        else:
            out["Rechnung Nachname"] = name
        if city_idx is not None:
            plz, city = lines[city_idx].split(None, 1)
            out["Rechnung PLZ"], out["Rechnung Stadt"] = plz, city
            street_lines = lines[1:city_idx]
            if street_lines:
                out["Rechnung Straße"] = street_lines[-1]
                if len(street_lines) > 1:
                    out["Rechnung Zusatz"] = ", ".join(street_lines[:-1])
            extra = lines[city_idx + 1:]
            if extra:
                out["Rechnung Zusatz"] = ", ".join(filter(None, [out.get("Rechnung Zusatz")] + extra))
        else:
            out["_unklar"] = True
            out["Rechnung Zusatz"] = ", ".join(lines[1:]) or None
    out = {k: v for k, v in out.items() if _val(v) is not None}
    if any(k in out for k in ("Rechnung Straße", "Rechnung PLZ", "Rechnung Stadt")):
        out["Rechnung Land"] = COUNTRY
    return out


# --------------------------------------------------------------------------- #
# Protokoll: Quellwert und Ergebnis vergleichen (ändert selbst nichts)
# --------------------------------------------------------------------------- #
def _log_date(log, sheet, source, field, raw, result):
    raw = _val(raw)
    if raw is None:
        return
    if result is None:
        ts = pd.to_datetime(raw, errors="coerce", format="mixed")
        reason = "Datum nicht lesbar" if pd.isna(ts) else "Datum vor 1900 (in Excel nicht darstellbar)"
        log.add(sheet, source, ERROR, field, f"{reason} \u2013 Feld bleibt leer.", raw)
    elif not re.match(r"\d{4}-\d{2}-\d{2}", str(raw)):
        log.add(sheet, source, ADJUSTED, field,
                "Unübliches Datumsformat \u2013 Tag und Monat könnten vertauscht sein.", raw, result)


def _log_bool(log, sheet, source, field, raw):
    raw = _val(raw)
    if raw is not None and str(raw).strip().lower() not in pr._YES | pr._NO:
        log.add(sheet, source, ADJUSTED, field, "Unbekannter Ja/Nein-Wert \u2013 als \u201eNein\u201c gewertet.",
                raw, "Nein")


def _log_phone(log, source, field, raw, result):
    raw = _val(raw)
    if raw is None:
        return
    if len(normalize_phone(raw)) > MAX_PHONE_LEN:
        log.add(SHEET_FILES, source, ADJUSTED, field,
                f"Länger als {MAX_PHONE_LEN} Zeichen \u2013 "
                + ("nur die erste erkannte Nummer übernommen" if result else "keine Nummer erkannt, Feld bleibt leer")
                + ", vollständiger Text steht in den Anmerkungen der Akte.", raw, result)
    elif len(re.sub(r"\D", "", result)) > MAX_PHONE_DIGITS:
        log.add(SHEET_FILES, source, ERROR, field,
                "Zu viele Ziffern \u2013 vermutlich mehrere Nummern in einem Feld.", raw, result)
    elif re.fullmatch(r"\d+", result):
        log.add(SHEET_FILES, source, ADJUSTED, field,
                "Telefonnummer ohne Vorwahl \u2013 keine Ländervorwahl ergänzt.", raw, result)
    elif not re.fullmatch(r"\+\d+", result):
        log.add(SHEET_FILES, source, ERROR, field,
                "Nicht als Telefonnummer erkannt \u2013 unverändert übernommen.", raw, result)
    elif result.startswith("+490"):
        log.add(SHEET_FILES, source, ERROR, field,
                "Telefonnummer enthält nach +49 noch eine 0 \u2013 vermutlich nicht wählbar.", raw, result)
    elif result != raw:
        log.add(SHEET_FILES, source, ADJUSTED, field, "In das internationale Format umgewandelt.",
                raw, result, info=True)


def _log_street(log, source, r, result):
    street, number = _val(r.get("p_street")), _val(r.get("p_hausnummer"))
    if number is None:
        return
    raw = f"Straße: {street or ''} | Hausnummer: {number}"
    if street is None:
        log.add(SHEET_FILES, source, ERROR, "Straße", "Hausnummer ohne Straße.", raw, result)
    elif result == str(street):
        rest = str(street).rstrip()[:-len(str(number))]
        if rest and not rest[-1].isspace():  # "Weg 17" + "7": Endung zufällig gleich?
            log.add(SHEET_FILES, source, ADJUSTED, "Straße",
                    "Hausnummer nicht angehängt, weil die Straße bereits so endet \u2013 bitte vergleichen.",
                    raw, result)
        else:
            log.add(SHEET_FILES, source, ADJUSTED, "Straße",
                    "Hausnummer stand bereits in der Straße und wurde nicht doppelt angehängt.",
                    raw, result, info=True)


def _recipient_issues(text, parsed, unclear) -> list:
    """Gründe, warum die Aufteilung des Rechnungsempfängers geprüft werden sollte."""
    if not parsed:
        return ["Rechnungsempfänger nicht auswertbar \u2013 keine Rechnungsdaten übernommen."]
    issues = []
    if unclear:
        issues.append("Adresse nicht erkannt.")
    data = None
    if text.startswith(("[", "{")):
        try:
            data = json.loads(text)
        except ValueError:
            issues.append("Angabe nicht lesbar (ungültiges JSON), als Freitext behandelt.")
    if isinstance(data, list):
        if len(data) > 1:
            issues.append(f"{len(data)} Empfänger hinterlegt, nur der erste wurde übernommen.")
        data = data[0] if data else None
    if isinstance(data, dict):
        name = _val(data.get("name")) or _val(data.get("vorname"))
        salutation = _val(data.get("anrede"))
        if not name:
            issues.append("Kein Name hinterlegt.")
        elif salutation in ("Herr", "Frau"):
            if len(str(name).split()) != 2:
                issues.append("Aufteilung in Vor- und Nachname nicht eindeutig.")
        elif salutation != "Institution":
            issues.append(f"Anrede \u201e{salutation or 'leer'}\u201c \u2013 Name wurde als Firma übernommen.")
        if any(k not in parsed for k in ("Rechnung Straße", "Rechnung PLZ", "Rechnung Stadt")):
            issues.append("Anschrift unvollständig.")
    else:
        if len(text.splitlines()[0].split()) != 2:
            issues.append("Aufteilung in Vor- und Nachname nicht eindeutig.")
        if not unclear and "Rechnung Straße" not in parsed:
            issues.append("Anschrift unvollständig.")
    return issues


def _log_recipient(log, source, raw, parsed, unclear):
    raw = _val(raw)
    if raw is None:
        return
    issues = _recipient_issues(str(raw).strip(), parsed, unclear)
    new = ", ".join(f"{k.replace('Rechnung ', '')}: {v}" for k, v in parsed.items())
    log.add(SHEET_FILES, source, ADJUSTED, "Rechnungsempfänger",
            " ".join(issues) or "Auf die Rechnung-Spalten aufgeteilt.", raw, new, info=not issues)


def _log_icd_fallback(log, sheet, source, rezept_row, result):
    if result and _val(rezept_row.get("diagnose")) is None:
        log.add(sheet, source, ADJUSTED, "Diagnose", "Kein Diagnosetext in der Verordnung \u2013 ICD-10-Code verwendet.",
                None, result, info=True)


def _log_file(log, source, r, row):
    """Blatt "Akten": alle Felder, die nicht 1:1 aus der Quelle stammen."""
    _log_date(log, SHEET_FILES, source, "Geburtsdatum", r.get("p_birth"), row["Geburtsdatum"])
    salutation = _val(r.get("p_anrede"))
    if salutation and row["Geschlecht"] is None:
        log.add(SHEET_FILES, source, ADJUSTED, "Geschlecht",
                "Geschlecht aus der Anrede nicht ableitbar \u2013 Feld bleibt leer.", salutation)
    for column, field in PHONE_COLUMNS:
        _log_phone(log, source, field, r.get(column), row[field])
    _log_street(log, source, r, row["Straße"])
    plz = _val(r.get("p_plz"))
    if plz and not re.fullmatch(r"\d{5}", str(plz)):
        log.add(SHEET_FILES, source, ADJUSTED, "Land",
                "PLZ ist nicht fünfstellig, Land wurde trotzdem auf \u201eDE\u201c gesetzt \u2013 Anschrift im Ausland?",
                f"PLZ: {plz}", row["Land"])


def _log_event(log, source, r, row, linked, rx, therapists):
    """Blatt "Termine": Ersatzwerte, Mehrdeutigkeiten und nicht auflösbare Bezüge."""
    def note(kind, field, text, old=None, new=None, info=False):
        log.add(SHEET_EVENTS, source, kind, field, text, old, new, info)

    if _val(r.get("title")) is None:
        note(ADJUSTED, "Terminbezeichnung", "Bezeichnung fehlte \u2013 Standardbezeichnung eingesetzt.",
             None, row["Terminbezeichnung"])
    _log_date(log, SHEET_EVENTS, source, "Beginn", r.get("start"), row["Beginn"])
    raw = _val(r.get("duration"))
    number = pd.to_numeric(raw, errors="coerce")
    if row["Dauer"] is None:
        if raw is not None:
            note(ERROR, "Dauer", "Dauer nicht lesbar und nicht aus Beginn/Ende berechenbar \u2013 Feld bleibt leer.", raw)
    elif raw is None or pd.isna(number):
        note(ADJUSTED, "Dauer", "Dauer fehlte oder war nicht lesbar \u2013 aus Beginn und Ende berechnet.",
             raw, row["Dauer"])
    elif number != row["Dauer"]:
        note(ADJUSTED, "Dauer", "Dauer auf ganze Minuten abgerundet.", raw, row["Dauer"])
    for column, field in (("wahrgenommen", "Wahrgenommen"), ("abgerechnet", "Fertig bearbeitet"),
                          ("abgesagt", "Anmerkungen (Abgesagt)"),
                          ("nicht_wahrgenommen", "Anmerkungen (Nicht erschienen)"),
                          ("hausbesuch", "Anmerkungen (Hausbesuch)")):
        _log_bool(log, SHEET_EVENTS, source, field, r.get(column))
    resource = _val(r.get("resource"))
    if resource is not None and not _val(therapists.get(resource)):
        note(ADJUSTED, "Anmerkungen (Therapeut)", "Therapeut nicht im Export enthalten \u2013 Angabe fehlt.", resource)
    if linked and rx is None:
        note(ERROR, "Diagnose", "Zugeordnete Verordnung nicht im Export enthalten \u2013 Diagnose fehlt.",
             "Verordnungs-ID: " + ", ".join(map(str, linked)))
    elif len(linked) > 1:
        note(ADJUSTED, "Diagnose", f"{len(linked)} Verordnungen zugeordnet, nur eine wurde übernommen.",
             "Verordnungs-ID: " + ", ".join(map(str, linked)), f"Verordnung {_val(rx.get('rezeptnr')) or rx['id']}")
    if rx is not None:
        _log_icd_fallback(log, SHEET_EVENTS, source, rx, row["Diagnose"])


def _log_finished_sheets(log, sheets):
    """Prüfungen auf den fertigen Blättern: Pflichtfelder, Importregeln, Excel-Zellgrenze."""
    for sheet, cols in REQUIRED_COLUMNS.items():
        for col in cols:
            for row, value in enumerate(sheets[sheet][col], start=2):
                if _val(value) is None and not log.has_error(sheet, row, col):
                    log.add_for_row(sheet, row, ERROR, col, "Pflichtfeld ist leer \u2013 Import lehnt die Zeile ggf. ab.")
    for sheet, column, problem, rows in _rule_findings(sheets):
        for row in rows:
            log.add_for_row(sheet, row, ERROR, column, f"{problem} \u2013 unverändert übernommen, bitte korrigieren.",
                            sheets[sheet][column].iloc[row - 2], sheets[sheet][column].iloc[row - 2])
    for sheet, df in sheets.items():
        for col in df.columns:
            for row, value in enumerate(df[col], start=2):
                if isinstance(value, str) and len(value) > table_io.MAX_EXCEL_CELL_LEN:
                    log.add_for_row(sheet, row, ADJUSTED, col,
                                    f"Text gekürzt: {len(value)} Zeichen, Excel erlaubt höchstens "
                                    f"{table_io.MAX_EXCEL_CELL_LEN} je Zelle.", value)


def _event_label(r) -> str:
    start = to_datetime_value(r.get("start"), with_time=True)
    when = f"{start:%d.%m.%Y %H:%M}" if start else _val(r.get("start"))
    return " ".join(str(x) for x in (when, _val(r.get("title"))) if x) or None


# --------------------------------------------------------------------------- #
# Blätter
# --------------------------------------------------------------------------- #
def file_numbers(tables) -> dict:
    """Patienten-ID -> laufende Nummer (1..n, alphabetisch – wie in der Patientenübersicht)."""
    ref = pr.patient_reference(tables["patienten"], anonymous=True)
    return dict(zip(ref["__pid"], ref[pr.RUNNING_NO_COL].astype(int)))


def _latest_diagnosis_by_patient(tables) -> dict:
    """Patienten-ID -> neueste Verordnungs-Zeile mit Diagnosetext oder ICD-10-Code."""
    if "rezepte" not in tables:
        return {}
    z = tables["rezepte"].copy()
    z["__sort"] = pr._col(z, "datum").fillna("")
    z = z.sort_values("__sort", kind="stable")
    result = {}
    for _, row in z.iterrows():
        if diagnosis_text(row):
            result[row["patienten_id"]] = row  # spätere Verordnungen überschreiben frühere
    return result


def build_files(tables, numbers, log=None) -> tuple:
    """Blatt "Akten". Gibt (DataFrame, [Nummern mit unklarem Rechnungsempfänger]) zurück."""
    log = log or Protocol()
    p = tables["patienten"].drop_duplicates("id")
    for idx, r in tables["patienten"][tables["patienten"].duplicated("id")].iterrows():
        log.add(SHEET_FILES, Source("patienten", idx, r["id"], numbers[r["id"]]), SKIPPED, None,
                "Datensatz-ID mehrfach vorhanden \u2013 nur der erste Datensatz wurde übernommen.",
                " ".join(str(x) for x in (_val(r.get("p_vname")), _val(r.get("p_name"))) if x))
    diagnoses = _latest_diagnosis_by_patient(tables)
    rows, unclear = [], []
    for idx, r in p.iterrows():
        nr = numbers[r["id"]]
        source = Source("patienten", idx, r["id"], nr)
        recipient = parse_recipient(r.get("rechnungsempfaenger"))
        is_unclear = recipient.pop("_unklar", False)
        if is_unclear:
            unclear.append(nr)
        _log_recipient(log, source, r.get("rechnungsempfaenger"), recipient, is_unclear)
        phones, remarks = {}, []
        for column, field_name in PHONE_COLUMNS:
            phones[field_name], rest = fit_phone(r.get(column))
            if rest:
                remarks.append(f"{field_name}: {rest}")
        rx = diagnoses.get(r["id"])
        diagnosis = diagnosis_text(rx) if rx is not None else None
        if rx is not None:
            _log_icd_fallback(log, SHEET_FILES, source, rx, diagnosis)
        salutation = str(_val(r.get("p_anrede")) or "").strip().lower()
        row = {
            "Nummer": nr,
            "Vorname": _val(r.get("p_vname")),
            "Nachname": _val(r.get("p_name")),
            "Akten-Typ": FILE_TYPE,
            "Geburtsdatum": to_datetime_value(r.get("p_birth"), with_time=False),
            "Geschlecht": GENDER_BY_SALUTATION.get(salutation),
            "Firmenkontakt": False,
            "Diagnose": diagnosis,
            "Straße": street_with_number(r.get("p_street"), r.get("p_hausnummer")),
            "PLZ": _val(r.get("p_plz")),
            "Stadt": _val(r.get("p_ort")),
            "Land": COUNTRY if any(_val(r.get(c)) for c in ("p_street", "p_plz", "p_ort")) else None,
            **phones,
            "Email": _val(r.get("p_email")),
            "Anmerkungen": "\n".join(remarks) or None,
            "Aktiv": True,
            "Status": ACTIVE_STATUS,
            **recipient,
            "__source": source,
        }
        _log_file(log, source, r, row)
        rows.append(row)
    df = pd.DataFrame(rows, columns=FILE_COLUMNS + ["__source"]).sort_values("Nummer", kind="stable")
    log.set_rows(SHEET_FILES, df.pop("__source"))
    return df.reset_index(drop=True), sorted(unclear)


def _event_prescriptions(tables) -> tuple:
    """(Termin-ID -> Verordnungs-Zeile der ersten zugeordneten Verordnung,
    Termin-ID -> [alle zugeordneten Verordnungs-IDs])."""
    if "rezepte_events" not in tables or "rezepte" not in tables:
        return {}, {}
    rx = {row["id"]: row for _, row in tables["rezepte"].iterrows()}
    re_ = tables["rezepte_events"].dropna(subset=["events_id"])
    result, linked = {}, {}
    for ev, rid in zip(re_["events_id"], re_["rezepte_id"]):
        if _val(rid) is not None and rid not in linked.setdefault(ev, []):
            linked[ev].append(rid)
        if ev not in result and rid in rx:
            result[ev] = rx[rid]
    return result, linked


def calendar_rooms(tables, numbers) -> tuple:
    """Jeder Therapeut (Kalender-Ressource) bekommt einen eigenen Raum, alphabetisch nummeriert.

    Berücksichtigt werden nur Ressourcen mit exportierten Terminen; Termine ohne Ressource bilden
    einen eigenen Kalender am Ende. Bei mehr als 8 Kalendern teilen sich die mit den wenigsten
    Terminen den letzten Raum. Gibt (Ressourcen-ID -> Raum, Raum -> Name(n)) zurück."""
    if "events" not in tables:
        return {}, {}
    e = tables["events"]
    used = pr._col(e, "resource")[pr._col(e, "patient_id").isin(list(numbers))].map(_val)
    counts = {}
    for resource in used:
        resource = _val(resource)
        counts[resource] = counts.get(resource, 0) + 1
    names = {}
    if "resources" in tables:
        names = dict(zip(tables["resources"]["id"], tables["resources"]["name"]))

    def label(resource):
        if resource is None:
            return "ohne Therapeut"
        return str(_val(names.get(resource)) or f"unbekannter Therapeut (ID {resource})")

    ordered = sorted(counts, key=lambda c: (c is None, label(c).casefold(), str(c)))
    own_room = ordered
    if len(ordered) > MAX_ROOM:
        busiest = sorted(ordered, key=lambda c: -counts[c])[:MAX_ROOM - 1]
        own_room = [c for c in ordered if c in busiest]
    rooms = {c: own_room.index(c) + 1 if c in own_room else MAX_ROOM for c in ordered}
    room_names = {}
    for resource, room in sorted(rooms.items(), key=lambda item: item[1]):
        room_names.setdefault(room, []).append(label(resource))
    return rooms, {room: ", ".join(found) for room, found in room_names.items()}


def _interval(row) -> tuple:
    start = row["Beginn"]
    return start, start + datetime.timedelta(minutes=max(row["Dauer"] or 0, 1))


def _clusters(rows) -> list:
    """Zusammenhängende Gruppen zeitlich überlappender Termine (nur Gruppen ab 2 Terminen)."""
    groups, end = [], None
    for row in sorted((r for r in rows if r["Beginn"] is not None), key=lambda r: r["Beginn"]):
        start, row_end = _interval(row)
        if groups and start < end:
            groups[-1].append(row)
            end = max(end, row_end)
        else:
            groups.append([row])
            end = row_end
    return [g for g in groups if len(g) > 1]


def _group_by(rows, *keys) -> list:
    groups = {}
    for row in rows:
        groups.setdefault(tuple(row[k] for k in keys), []).append(row)
    return list(groups.values())


def _describe(row) -> str:
    start, end = _interval(row)
    return f"{start:%d.%m.%Y %H:%M}\u2013{end:%H:%M} {row['Terminbezeichnung']}"


def _merge_group(group, log) -> dict:
    """Parallele Termine desselben Patienten beim selben Therapeuten -> ein Kalendereintrag.

    Maßgeblich ist der längste Termin, kürzere Leistungen stehen in den Anmerkungen. Ragt eine Leistung
    über ihn hinaus (nur teilweise Überschneidung), reicht der Eintrag vom frühesten Beginn bis zum
    spätesten Ende, damit keine Behandlungszeit verloren geht."""
    main = max(group, key=lambda r: r["Dauer"])  # bei gleicher Dauer der frühere
    start = min(_interval(r)[0] for r in group)
    end = max(_interval(r)[1] for r in group)
    extended = (start, end) != _interval(main)
    flags = ("Wahrgenommen", "Fertig bearbeitet")
    differing = [f for f in flags if len({r[f] for r in group}) > 1]
    same_notes = len({r["Anmerkungen"] for r in group}) == 1
    lines = [f"Zusammengefasst aus {len(group)} parallelen Terminen:"]
    for r in group:
        status = ", ".join(f"{f}: {'ja' if r[f] else 'nein'}" for f in differing)
        part_start, part_end = _interval(r)
        lines.append(f"- {part_start:%H:%M}\u2013{part_end:%H:%M} {r['Terminbezeichnung']}"
                     + (f" ({status})" if status else ""))
        if not same_notes and r["Anmerkungen"]:
            lines.append(r["Anmerkungen"])
    if same_notes and group[0]["Anmerkungen"]:
        lines.append(group[0]["Anmerkungen"])
    diagnoses = list(dict.fromkeys(r["Diagnose"] for r in group if r["Diagnose"]))
    diagnosis = "; ".join(diagnoses) or None
    if len(diagnoses) > 1 and len(diagnosis) > MAX_DIAGNOSIS_LEN:
        log.add(SHEET_EVENTS, main["__source"], ADJUSTED, "Diagnose",
                "Diagnosen der zusammengefassten Termine sind gemeinsam zu lang \u2013 nur die erste übernommen, "
                "alle stehen in den Anmerkungen.", diagnosis, diagnoses[0])
        lines.append(f"Diagnosen: {diagnosis}")
        diagnosis = diagnoses[0]
    merged = {
        **main, "Beginn": start, "Dauer": int((end - start).total_seconds() // 60),
        "Terminbezeichnung": " + ".join(dict.fromkeys(r["Terminbezeichnung"] for r in [main] + group)),
        "Diagnose": diagnosis, "Anmerkungen": "\n".join(lines), "__merged": True,
        "Wahrgenommen": any(r["Wahrgenommen"] for r in group),
        "Fertig bearbeitet": all(r["Fertig bearbeitet"] for r in group),
    }
    for r in group:
        r["__into"] = merged
        log.merge_row(SHEET_EVENTS, r["__source"], merged["__source"])
    log.add(SHEET_EVENTS, merged["__source"], ADJUSTED, None,
            f"{len(group)} parallele Termine desselben Patienten beim selben Therapeuten zu einem zusammengefasst."
            + (" Sie überschnitten sich nur teilweise, der Eintrag umfasst den gesamten Zeitraum "
               "\u2013 bitte prüfen." if extended else "")
            + (f" Unterschiedlich war: {', '.join(differing)} \u2013 bitte prüfen." if differing else ""),
            " | ".join(map(_describe, group)), _describe(merged), info=not (differing or extended))
    return merged


def _merge_same_patient(rows, log) -> list:
    result = []
    for candidates in _group_by(rows, "Akte Nummer", "__resource", "__cancelled"):
        groups = _clusters([r for r in candidates if r["Dauer"] is not None])
        absorbed = {id(r) for group in groups for r in group}
        result += [r for r in candidates if id(r) not in absorbed]
        result += [_merge_group(group, log) for group in groups]
    return result


def _separate_overlaps(rows, room_names, log, variant) -> list:
    """Übrige Überschneidungen (verschiedene Patienten) auflösen. Gibt die zu exportierenden Termine zurück.

    Möglichst viele Termine behalten ihren Raum: bei Konflikten bleibt der früher endende, abgesagte
    Termine weichen zuerst. Für den anderen Termin gilt der Reihe nach:
    1. Ausweichraum, der keinem Therapeuten gehört
    2. Variante A: zu dieser Zeit freier Raum eines anderen Therapeuten
    3. Variante B (oder kein Raum frei): nicht exportieren, nur im Protokoll aufführen"""
    booked = {}  # (Raum, Tag) -> [Termin]

    def conflicts(room, start, end):
        found = {id(r): r for day in (start.date(), end.date()) for r in booked.get((room, day), [])}
        return [r for r in found.values() if start < _interval(r)[1] and end > _interval(r)[0]]

    def book(row):
        start, end = _interval(row)
        for day in {start.date(), end.date()}:
            booked.setdefault((row["Raum"], day), []).append(row)

    # Erst alle eigenen Räume belegen, damit niemand den Raum eines Kollegen blockiert
    displaced = []
    timed = [row for row in rows if row["Beginn"] is not None]
    for row in sorted(timed, key=lambda r: (r["__cancelled"], _interval(r)[1], r["Beginn"])):
        others = conflicts(row["Raum"], *_interval(row))
        if others:
            displaced.append((row, others))
        else:
            book(row)

    usage = {}
    for row in rows:
        usage[row["Raum"]] = usage.get(row["Raum"], 0) + 1
    spare = [room for room in range(1, MAX_ROOM + 1) if room not in room_names]
    foreign = sorted(room_names, key=lambda room: (usage.get(room, 0), room)) if variant.use_foreign_rooms else []
    dropped = set()
    for row, others in sorted(displaced, key=lambda item: (item[0]["__cancelled"], item[0]["Beginn"])):
        own, therapist = row["Raum"], room_names[row["Raum"]]
        partners = "; ".join(f"Akte {r['Akte Nummer']}, {_describe(r)}" for r in others)
        reason = f"Überschneidet sich in Raum {own} ({therapist}) mit: {partners}"
        room = next((r for r in spare + foreign if not conflicts(r, *_interval(row))), None)
        if room is None:
            row["__solution"] = "Nicht exportiert"
            why = "Kein Raum frei" if variant.use_foreign_rooms else "In dieser Variante weggelassen"
            row["__problem"] = f"{reason}. {why} \u2013 bitte bei Bedarf von Hand in Lemniscus anlegen."
            log.add(SHEET_EVENTS, row["__source"], SKIPPED, "Raum", row["__problem"], _describe(row))
            dropped.add(id(row))
            continue
        if room in room_names:
            row["__solution"], row["__guest"] = "Raum eines anderen Therapeuten", True
            row["__problem"] = f"{reason}. In den zu dieser Zeit freien Raum {room} ({room_names[room]}) gelegt."
            warning = (f"ACHTUNG: Termin gehört zu {therapist}, liegt wegen einer Überschneidung "
                       f"in Raum {room} ({room_names[room]}).")
            row["Anmerkungen"] = "\n".join(filter(None, [warning, row["Anmerkungen"]]))
        else:
            row["__solution"] = "Ausweichraum"
            row["__problem"] = f"{reason}. In Ausweichraum {room} gelegt."
        log.add(SHEET_EVENTS, row["__source"], ADJUSTED, "Raum", row["__problem"], own, room)
        row["Raum"] = room
        book(row)
    return [row for row in rows if id(row) not in dropped]


def _resolve_parallel_events(rows, room_names, log, variant) -> list:
    """Lemniscus lehnt gleiche Startzeiten und Überschneidungen im selben Raum ab.

    1. Gleicher Patient, gleicher Therapeut (z. B. "KG" + "Wärme"): ein Termin, kein Ausweichraum nötig.
    2. Rest: siehe _separate_overlaps(), abhängig von der Variante. Alle betroffenen Termine stehen gruppiert auf dem Blatt "Parallele Termine"."""
    groups = [g for same_room in _group_by(rows, "Raum") for g in _clusters(same_room)]
    original_room = {id(r): r["Raum"] for g in groups for r in g}
    result = _separate_overlaps(_merge_same_patient(rows, log), room_names, log, variant)
    groups.sort(key=lambda g: g[0]["Beginn"])
    for number, group in enumerate(groups, start=1):
        for row in group:
            final = row.get("__into", row)
            solution, reasons = [], []
            if final.get("__merged"):
                solution.append("Zusammengefasst")
                reasons.append(f"Gleicher Patient, gleicher Therapeut: jetzt ein Termin {_describe(final)}.")
            if final.get("__problem"):
                solution.append(final["__solution"])
                reasons.append(final["__problem"])
            start, end = _interval(row)
            log.add_parallel(number, row["__source"], room_names[original_room[id(row)]], start, end,
                             row["Terminbezeichnung"], row["__cancelled"], original_room[id(row)],
                             None if final.get("__solution") == "Nicht exportiert" else final["Raum"],
                             " + ".join(solution) or "Unverändert",
                             " ".join(reasons) or "Behält seinen Raum, der parallele Termin wurde angepasst.")
    return result


def _shorten_title(row, log):
    title = row["Terminbezeichnung"]
    if len(title) <= MAX_EVENT_TITLE_LEN:
        return
    row["Terminbezeichnung"] = title[:MAX_EVENT_TITLE_LEN - 1].rstrip() + "\u2026"
    merged = row.get("__merged", False)
    if not merged:  # sonst stehen die Einzelbezeichnungen schon in den Anmerkungen
        row["Anmerkungen"] = "\n".join(filter(None, [f"Bezeichnung: {title}", row["Anmerkungen"]]))
    log.add(SHEET_EVENTS, row["__source"], ADJUSTED, "Terminbezeichnung",
            f"Länger als {MAX_EVENT_TITLE_LEN} Zeichen \u2013 gekürzt, vollständige Bezeichnung steht in den "
            "Anmerkungen.", title, row["Terminbezeichnung"], info=merged)


def build_events(tables, numbers, log=None, variant=None) -> tuple:
    """Blatt "Termine". Gibt (DataFrame, Anzahl übersprungener Termine ohne bekannten Patienten) zurück."""
    log = log or Protocol()
    if "events" not in tables:
        return pd.DataFrame(columns=EVENT_COLUMNS), 0
    e = tables["events"]
    therapists = {}
    if "resources" in tables:
        therapists = dict(zip(tables["resources"]["id"], tables["resources"]["name"]))
    rooms, room_names = calendar_rooms(tables, numbers)
    prescriptions, linked = _event_prescriptions(tables)

    rows, skipped = [], 0
    for idx, r in e.iterrows():
        pid = _val(r.get("patient_id"))
        source = Source("events", idx, r["id"], numbers.get(pid), _event_label(r))
        if pid is None:
            # Blocker wie "Flexzeit" – keine Akte
            log.add(SHEET_EVENTS, source, SKIPPED, None, "Termin ohne Patient (z. B. Blocker).", info=True)
            continue
        if pid not in numbers:
            log.add(SHEET_EVENTS, source, SKIPPED, None,
                    "Patient nicht im Export enthalten (vermutlich gelöscht).", f"Patienten-ID: {pid}")
            skipped += 1
            continue
        rx = prescriptions.get(r["id"])
        notes = []
        if to_bool(r.get("abgesagt")):
            notes.append("Abgesagt")
        if to_bool(r.get("nicht_wahrgenommen")):
            notes.append("Nicht erschienen")
        if to_bool(r.get("hausbesuch")):
            notes.append("Hausbesuch")
        therapist = therapists.get(_val(r.get("resource")))
        if therapist:
            notes.append(f"Therapeut: {therapist}")
        if rx is not None and _val(rx.get("rezeptnr")):
            series = _val(r.get("eventsequenz"))
            notes.append(f"Verordnung {rx['rezeptnr']}" + (f", Termin {series}" if series else ""))
        for col in ("description", "memo"):
            if _val(r.get(col)):
                notes.append(str(r[col]).strip())
        start = to_datetime_value(r.get("start"), with_time=True)
        duration = pd.to_numeric(_val(r.get("duration")), errors="coerce")
        if pd.isna(duration):  # Pflichtfeld: ersatzweise aus Ende - Beginn
            end = to_datetime_value(r.get("end"), with_time=True)
            if start and end and end > start:
                duration = (end - start).total_seconds() // 60
        row = {
            "Akte Nummer": numbers[pid],
            "Terminbezeichnung": str(_val(r.get("title")) or DEFAULT_EVENT_TITLE),
            "Beginn": start,
            "Dauer": int(duration) if pd.notna(duration) else None,
            "Diagnose": diagnosis_text(rx) if rx is not None else None,
            "Raum": rooms[_val(r.get("resource"))],
            "Wahrgenommen": to_bool(r.get("wahrgenommen")),
            "Fertig bearbeitet": to_bool(r.get("abgerechnet")),
            "Anmerkungen": "\n".join(notes) or None,
            "__sort": str(_val(r.get("start")) or ""),
            "__source": source,
            "__cancelled": to_bool(r.get("abgesagt")),
            "__resource": _val(r.get("resource")),
        }
        _log_event(log, source, r, row, linked.get(r["id"], []), rx, therapists)
        rows.append(row)
    rows = _resolve_parallel_events(rows, room_names, log, variant or VARIANT_MOVE)
    for row in rows:
        _shorten_title(row, log)
    counts, guests = {}, {}
    for row in rows:
        counts[row["Raum"]] = counts.get(row["Raum"], 0) + 1
        if row.get("__guest"):
            guests[row["Raum"]] = guests.get(row["Raum"], 0) + 1
    log.set_rooms(room_names, counts, guests)
    df = pd.DataFrame(rows, columns=EVENT_COLUMNS + ["__sort", "__source"])
    df = df.sort_values(["Akte Nummer", "__sort"], kind="stable").drop(columns="__sort")
    log.set_rows(SHEET_EVENTS, df.pop("__source"))
    return df.reset_index(drop=True), skipped


def build_notes(tables, numbers, log=None) -> pd.DataFrame:
    """Blatt "Notizen": Termindokumentation, Notizen, Befunde, Therapieberichte, Fragebögen."""
    log = log or Protocol()
    notes = []

    def make_source(table, idx, row, pid, title, when):
        moment = to_datetime_value(when, with_time=True)
        shown = f"{moment:%d.%m.%Y %H:%M}" if moment else _val(when)
        return Source(table, idx, row["id"], numbers.get(pid), " ".join(str(x) for x in (shown, title) if x))

    def add(table, idx, row, pid, title, when, text, no_patient_is_normal=False):
        text, pid = _val(text), _val(pid)
        source = make_source(table, idx, row, pid, title, when)
        if pid is None:
            log.add(SHEET_NOTES, source, SKIPPED, None, "Kein Patient zugeordnet.", text, info=no_patient_is_normal)
        elif pid not in numbers:
            log.add(SHEET_NOTES, source, SKIPPED, None,
                    f"Patient nicht im Export enthalten (vermutlich gelöscht), Patienten-ID: {pid}", text)
        elif text is None:
            log.add(SHEET_NOTES, source, SKIPPED, "Text", "Eintrag ohne Inhalt.")
        else:
            moment = to_datetime_value(when, with_time=True)
            _log_date(log, SHEET_NOTES, source, "Zeitpunkt", when, moment)
            notes.append({"Akte Nummer": numbers[pid], "Titel": title,
                          "Zeitpunkt": moment, "Text": str(text),
                          "__sort": str(_val(when) or ""), "__source": source})

    # 1. Termindokumentation (Zeitpunkt = Terminbeginn, wie im Beispiel)
    if "events" in tables:
        for idx, r in tables["events"].iterrows():
            keyword, doc = _val(r.get("dok_stichwort")), _val(r.get("dokumentation"))
            if keyword is None and doc is None:
                continue
            text = "\n\n".join(x for x in [f"Stichwort: {keyword}" if keyword else None, doc] if x)
            add("events", idx, r, r.get("patient_id"), NOTE_TITLE_EVENT_DOC, r.get("start"), text)

    # 2. Notizen (history) – auch solche an Verordnungen/Terminen, über den Patientenbezug
    if "history" in tables:
        resolver = pr._RefResolver(tables)
        h = tables["history"]
        pids, refs = resolver.apply(h)
        for (idx, r), pid, ref in zip(h.iterrows(), pids, refs):
            title = _val(r.get("stichwort")) or "Notiz"
            parts = [_val(r.get("text"))]
            if ref and ref != "Patient":
                parts.append(f"(Bezug: {ref})")
            if _val(r.get("bearbeiter")):
                parts.append(f"Bearbeiter: {r['bearbeiter']}")
            # Notizen zu Praxis o. Ä. haben planmäßig keinen Patienten
            add("history", idx, r, pid, str(title), r.get("datum"), "\n".join(str(p) for p in parts if p),
                no_patient_is_normal=_val(r.get("reftable")) not in ("patienten", "rezepte", "events"))

    # 3. Befunde aus dem Körperschema
    if "anatomy_patienten" in tables:
        views = {}
        if "anatomy" in tables:
            views = dict(zip(tables["anatomy"]["id"], tables["anatomy"]["name"].map(pr.view_label)))
        for idx, r in tables["anatomy_patienten"].iterrows():
            title = _val(r.get("title"))
            view = views.get(_val(r.get("id_region")))
            text = "\n".join(str(x) for x in [title, f"Ansicht: {view}" if view else None,
                                              _val(r.get("notes"))] if x)
            add("anatomy_patienten", idx, r, r.get("id_patient"),
                f"{NOTE_TITLE_FINDING}: {title}" if title else NOTE_TITLE_FINDING, r.get("timestamp"), text)

    # 4. Therapieberichte aus Verordnungen
    if "rezepte" in tables:
        for idx, r in tables["rezepte"].iterrows():
            report = _val(r.get("tp_therapiebericht"))
            if report is None:
                continue
            nr = _val(r.get("rezeptnr"))
            outcome = _val(r.get("tp_erfolg"))
            text = report + (f"\n\nTherapieerfolg: {outcome}" if outcome else "")
            add("rezepte", idx, r, r["patienten_id"],
                f"{NOTE_TITLE_REPORT} Verordnung {nr}" if nr else NOTE_TITLE_REPORT,
                _val(r.get("tp_erstellt_am")) or r.get("datum"), text)

    # 5. Fragebögen: "Frage: Antwort" je Zeile (direkt über die Patienten-ID zugeordnet)
    needed = ("kartei_history", "kartei_content", "pat_property")
    if all(n in tables for n in needed):
        props = tables["pat_property"].copy()
        props["__sort"] = pd.to_numeric(pr._col(props, "sortierung"), errors="coerce").fillna(0)
        props = props.sort_values("__sort", kind="stable")
        labels = dict(zip(props["id"], props["label"].fillna("Frage")))
        order = {pid: i for i, pid in enumerate(props["id"])}
        types = dict(zip(props["id"], pr._col(props, "proptyp")))
        names = {}
        if "kartei" in tables:
            names = dict(zip(tables["kartei"]["id"], tables["kartei"]["karteiname"]))
        content = tables["kartei_content"]
        for idx, h in tables["kartei_history"].iterrows():
            kartei = _val(names.get(h.get("kartei_id")))
            title = f"Fragebogen {kartei}" if kartei else "Fragebogen"
            source = make_source("kartei_history", idx, h, _val(h.get("patienten_id")), title, h.get("datum"))
            answers = content[content["kartei_history_id"] == h["id"]]
            answers = answers.assign(__o=answers["kartei_property_id"].map(order)).sort_values("__o")
            lines = []
            for prop, val in zip(answers["kartei_property_id"], answers["content"]):
                if _val(val) is None:
                    continue
                if prop not in labels:
                    if source.number is not None:
                        log.add(SHEET_NOTES, source, ADJUSTED, "Text",
                                "Antwort weggelassen, weil die zugehörige Frage nicht im Export enthalten ist.", val)
                    continue
                if types.get(prop) == "CHK":
                    if source.number is not None:
                        _log_bool(log, SHEET_NOTES, source, f"Text (Frage \u201e{labels[prop]}\u201c)", val)
                    val = "Ja" if to_bool(val) else "Nein"
                lines.append(f"{labels[prop]}: {val}")
            add("kartei_history", idx, h, h.get("patienten_id"), title, h.get("datum"), "\n".join(lines))

    df = pd.DataFrame(notes, columns=NOTE_COLUMNS + ["__sort", "__source"])
    df = df.sort_values(["Akte Nummer", "__sort"], kind="stable").drop(columns="__sort")
    log.set_rows(SHEET_NOTES, df.pop("__source"))
    return df.reset_index(drop=True)


def build_insurance(tables, numbers, log=None) -> pd.DataFrame:
    """Zusatzblatt "Versicherung" (in der Vorlage nicht vorgesehen)."""
    log = log or Protocol()
    p = tables["patienten"].drop_duplicates("id")
    sources = []
    for idx, r in p.iterrows():
        source = Source("patienten", idx, r["id"], numbers[r["id"]])
        sources.append(source)
        until = r.get("p_zuzahlungsbefreit_bis")
        _log_date(log, SHEET_INSURANCE, source, "Geburtsdatum", r.get("p_birth"),
                  to_datetime_value(r.get("p_birth"), with_time=False))
        _log_date(log, SHEET_INSURANCE, source, "Zuzahlungsbefreit bis", until,
                  to_datetime_value(until, with_time=False))
        _log_bool(log, SHEET_INSURANCE, source, "Privatversichert", r.get("p_privatversichert"))
        _log_bool(log, SHEET_INSURANCE, source, "Zuzahlungsbefreit", r.get("p_zuzahlungsbefreit"))
    log.set_rows(SHEET_INSURANCE, sorted(sources, key=lambda s: s.number))
    df = pd.DataFrame({
        "Akte Nummer": p["id"].map(numbers),
        "Nachname": pr._col(p, "p_name"),
        "Vorname": pr._col(p, "p_vname"),
        "Geburtsdatum": pr._col(p, "p_birth").map(lambda v: to_datetime_value(v, with_time=False)),
        "Krankenkasse": pr._col(p, "p_krankenkasse"),
        "IK Krankenkasse": pr._col(p, "p_ik"),
        "Versichertennummer": pr._col(p, "p_vnr"),
        "Versichertenstatus": pr._col(p, "p_vs"),
        "Privatversichert": pr._col(p, "p_privatversichert").map(to_bool),
        "Zuzahlungsbefreit": pr._col(p, "p_zuzahlungsbefreit").map(to_bool),
        "Zuzahlungsbefreit bis": pr._col(p, "p_zuzahlungsbefreit_bis").map(
            lambda v: to_datetime_value(v, with_time=False)),
    })
    return df.sort_values("Akte Nummer", kind="stable").reset_index(drop=True)


# --------------------------------------------------------------------------- #
# Schreiben im Vorlagen-Format
# --------------------------------------------------------------------------- #
def _write_sheet(workbook, name, df, widths):
    ws = workbook.add_worksheet(name)
    base = {"font_name": "Arial", "font_size": 10}
    header = workbook.add_format({**base, "bold": True})
    header_filled = workbook.add_format({**base, "bold": True, "bg_color": HEADER_FILL})
    plain = workbook.add_format(base)
    date_fmt = workbook.add_format({**base, "num_format": "dd.mm.yyyy"})
    datetime_fmt = workbook.add_format({**base, "num_format": "dd.mm.yyyy hh:mm"})
    text_fmt = workbook.add_format({**base, "num_format": "@"})
    limit = table_io.MAX_EXCEL_CELL_LEN - len(table_io.TRUNCATION_NOTE)

    for col_letter, width in widths.items():
        idx = _col_index(col_letter)
        ws.set_column(idx, idx, width - _WIDTH_PADDING)
    for c, title in enumerate(df.columns):
        ws.write_string(0, c, title, header_filled if (name, title) in FILLED_HEADERS else header)

    for r, row in enumerate(df.itertuples(index=False), start=1):
        for c, value in enumerate(row):
            value = _val(value)
            if value is None:
                continue
            if hasattr(value, "item") and not isinstance(value, (str, bytes)):
                value = value.item()  # numpy-Skalare -> Python-Typen
            column = df.columns[c]
            if isinstance(value, bool):
                ws.write_boolean(r, c, value, plain)
            elif isinstance(value, (datetime.datetime, datetime.date)):
                fmt = datetime_fmt if column in DATETIME_COLUMNS else date_fmt
                if not isinstance(value, datetime.datetime):
                    value = datetime.datetime(value.year, value.month, value.day)
                ws.write_datetime(r, c, value, fmt)
            elif isinstance(value, (int, float)) and not isinstance(value, bool):
                ws.write_number(r, c, value, plain)
            else:
                text = str(value)
                if len(text) > table_io.MAX_EXCEL_CELL_LEN:
                    text = text[:limit] + table_io.TRUNCATION_NOTE
                ws.write_string(r, c, text, text_fmt if (name, column) in TEXT_FORMAT_COLUMNS else plain)
    return ws


def _col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch.upper()) - 64)
    return n - 1


def build_lemniscus(tables, log=None) -> tuple:
    """Alle Blätter (Name -> DataFrame) + Zusatzinfos für das Ergebnis (Variante A).
    Auffälligkeiten je Eintrag landen im übergebenen Protokoll."""
    builds, skipped, unclear = _build_variants(tables, log or Protocol(), [VARIANT_MOVE])
    return builds[0][1], skipped, unclear


def _build_variants(tables, base_log, variants) -> tuple:
    """([(Variante, Blätter, Protokoll)], übersprungene Termine, unklare Rechnungsempfänger).

    Nur die Termine unterscheiden sich; alle anderen Blätter werden einmal gebaut. Gibt es nichts
    aufzulösen, wären die Varianten gleich – dann entsteht nur die erste."""
    numbers = file_numbers(tables)
    files, unclear = build_files(tables, numbers, base_log)
    notes = build_notes(tables, numbers, base_log)
    insurance = build_insurance(tables, numbers, base_log)
    builds, skipped = [], 0
    for variant in variants:
        # Bei nur einer Variante direkt ins übergebene Protokoll schreiben
        log = base_log if len(variants) == 1 else base_log.copy()
        events, skipped = build_events(tables, numbers, log, variant)
        sheets = {SHEET_FILES: files, SHEET_NOTES: notes, SHEET_EVENTS: events, SHEET_INSURANCE: insurance}
        _log_finished_sheets(log, sheets)
        builds.append((variant, sheets, log))
        if not log.has_variant_solutions():
            break
    return builds, skipped, unclear


def write_lemniscus(sheets: dict, out_path: str) -> dict:
    widths = {SHEET_FILES: FILE_WIDTHS, SHEET_NOTES: NOTE_WIDTHS,
              SHEET_EVENTS: EVENT_WIDTHS, SHEET_INSURANCE: INSURANCE_WIDTHS}
    # Text bleibt immer Text (keine Formeln/Links aus Inhalten wie "=> Besserung")
    workbook = xlsxwriter.Workbook(out_path, {"strings_to_formulas": False, "strings_to_urls": False})
    try:
        for name, df in sheets.items():
            _write_sheet(workbook, name, df, widths[name])
    finally:
        workbook.close()
    return {name: len(df) for name, df in sheets.items()}


def _ensure_writable(*paths):
    """PermissionError, bevor etwas geschrieben wird, wenn eine Datei noch in Excel geöffnet ist.
    So passen Export und Protokoll immer zusammen."""
    for path in paths:
        if os.path.exists(path):
            with open(path, "r+b"):
                pass


def _patient_names(tables) -> dict:
    """Akte Nummer -> (Nachname, Vorname, Geburtsdatum) für das Protokoll."""
    ref = pr.patient_reference(tables["patienten"], anonymous=True)
    return {int(nr): tuple(rest) for nr, *rest in
            zip(ref[pr.RUNNING_NO_COL], ref["Nachname"], ref["Vorname"], ref["Geburtsdatum"])}


def export_lemniscus(folder: str, out_path: str) -> LemniscusResult:
    """Komplettablauf: Export-Ordner lesen -> Lemniscus-Format bauen -> Excel und Protokoll schreiben."""
    tables, missing = pr.load_export_folder(folder)
    needed = {"events", "resources", "rezepte", "rezepte_events", "history",
              "anatomy", "anatomy_patienten", "kartei", "kartei_history", "kartei_content", "pat_property"}
    missing = [m for m in missing if m in needed]
    builds, skipped, unclear = _build_variants(tables, Protocol(), VARIANTS)
    # Ohne Unterschied zwischen den Varianten bleibt es bei einer Datei mit dem gewählten Namen
    paths = [out_path] if len(builds) == 1 else [variant_path(out_path, v) for v, _, _ in builds]
    _ensure_writable(*paths, *map(protocol_path, paths))
    names = _patient_names(tables)
    files = []
    for path, (variant, sheets, log) in zip(paths, builds):
        frames = log.frames(names, list(sheets))
        counts = write_lemniscus(sheets, path)
        affected = log.variant_event_count()
        info = [(variant.title, f"{variant.description} Betroffene Termine: {affected}, siehe Blatt "
                                "\u201eParallele Termine\u201c.")] if len(builds) > 1 else []
        write_protocol(frames, protocol_path(path), path, folder, missing, info)
        files.append(ExportedFile(variant, path, counts, len(frames[SHEET_REVIEW]), affected))
    sheets, log = builds[0][1], builds[0][2]
    return LemniscusResult(out_path=paths[0], sheet_counts=files[0].sheet_counts, files=files,
                           protocol_path=protocol_path(paths[0]), review_count=files[0].review_count,
                           rooms=log.room_names,
                           missing_tables=missing,
                           skipped_events=skipped, unparsed_recipients=unclear,
                           missing_required=check_required(sheets),
                           rule_violations=check_import_rules(sheets))


def check_required(sheets: dict) -> dict:
    """Zählt leere Pflichtfelder je Blatt (nur Spalten mit mindestens einer Lücke)."""
    result = {}
    for sheet, cols in REQUIRED_COLUMNS.items():
        df = sheets.get(sheet)
        if df is None:
            continue
        gaps = {c: int(df[c].map(lambda v: _val(v) is None).sum()) for c in cols}
        gaps = {c: n for c, n in gaps.items() if n}
        if gaps:
            result[sheet] = gaps
    return result


def check_import_rules(sheets: dict) -> list:
    """Prüft Diagnose und Termindauer gegen die Importregeln der Vorlage.

    Es wird nur gemeldet, nicht verändert (Diagnosen nicht stillschweigend kürzen).
    Leere Werte sind hier kein Fehler; fehlende Pflichtfelder meldet check_required().
    Gibt [(Blatt, Beschreibung, [Excel-Zeilen])] zurück."""
    return [(sheet, problem, rows) for sheet, _, problem, rows in _rule_findings(sheets)]


def _rule_findings(sheets: dict) -> list:
    """Wie check_import_rules(), zusätzlich mit Spalte: [(Blatt, Spalte, Beschreibung, [Excel-Zeilen])]."""
    def too_long(v):
        return len(str(v)) > MAX_DIAGNOSIS_LEN

    def has_forbidden_chars(v):
        return any(c in str(v) for c in FORBIDDEN_DIAGNOSIS_CHARS)

    def bad_duration(v):
        return not MIN_DURATION <= v <= MAX_DURATION

    long_text = f"Diagnose länger als {MAX_DIAGNOSIS_LEN} Zeichen"
    chars_text = "Diagnose mit unzulässigem Zeichen (< oder >)"
    rules = [
        (SHEET_FILES, "Diagnose", long_text, too_long),
        (SHEET_FILES, "Diagnose", chars_text, has_forbidden_chars),
        (SHEET_EVENTS, "Diagnose", long_text, too_long),
        (SHEET_EVENTS, "Diagnose", chars_text, has_forbidden_chars),
        (SHEET_EVENTS, "Dauer", f"Dauer nicht zwischen {MIN_DURATION} und {MAX_DURATION} Minuten", bad_duration),
    ]
    result = []
    for sheet, column, problem, is_bad in rules:
        if sheet not in sheets:
            continue
        # Zeile 1 ist die Kopfzeile, die Daten beginnen in Excel-Zeile 2
        rows = [i for i, v in enumerate(sheets[sheet][column], start=2) if _val(v) is not None and is_bad(v)]
        if rows:
            result.append((sheet, column, problem, rows))
    return result
