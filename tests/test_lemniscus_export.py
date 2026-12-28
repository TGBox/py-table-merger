# type: ignore
"""Tests für den Lemniscus-Export (Importformat laut Kundenvorlage)."""
import datetime
import os
import sys
import unittest

import openpyxl
import pandas as pd

current_dir = os.path.dirname(os.path.abspath(__file__))
root_dir = os.path.abspath(os.path.join(current_dir, ".."))
if root_dir not in sys.path:
    sys.path.insert(0, root_dir)
if current_dir not in sys.path:
    sys.path.insert(0, current_dir)

from src.lemniscus import lemniscus_export as lx
from src.lemniscus import protocol
from tests.test_patient_record_export import PatientRecordTestBase, write_csv

TEMPLATE = os.path.join(current_dir, "fixtures", "lemniscus", "akten-vorlage.xlsx")


def _column_widths(path) -> dict:
    """(Blattname, Spaltennummer) -> Breite aus den <col>-Elementen der xlsx-Datei."""
    import re
    import zipfile
    wb = openpyxl.load_workbook(path)
    result = {}
    with zipfile.ZipFile(path) as z:
        for i, name in enumerate(wb.sheetnames, start=1):
            xml = z.read(f"xl/worksheets/sheet{i}.xml").decode("utf-8")
            for lo, hi, width in re.findall(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', xml):
                for col in range(int(lo), int(hi) + 1):
                    result[(name, col)] = float(width)
    return result


class TestHelpers(unittest.TestCase):
    def test_normalize_phone(self):
        self.assertEqual(lx.normalize_phone("0451 27798"), "+4945127798")
        self.assertEqual(lx.normalize_phone("0175 233 0733"), "+491752330733")
        self.assertEqual(lx.normalize_phone("0049 172/123-45"), "+4917212345")
        self.assertEqual(lx.normalize_phone("+49 (0)172 12345"), "+4917212345")
        self.assertEqual(lx.normalize_phone("880332"), "880332")  # ohne Vorwahl: nicht raten
        self.assertEqual(lx.normalize_phone("nur abends"), "nur abends")
        self.assertIsNone(lx.normalize_phone(None))

    def test_street_with_number(self):
        self.assertEqual(lx.street_with_number("Kohlenhof", "7"), "Kohlenhof 7")
        self.assertEqual(lx.street_with_number("Kohlenhof 7", "7"), "Kohlenhof 7")
        self.assertEqual(lx.street_with_number("Kohlenhof", None), "Kohlenhof")

    def test_diagnosis_text_falls_back_to_icd(self):
        self.assertEqual(lx.diagnosis_text({"diagnose": "Gangstörung", "icd10_1": "R26.2"}), "Gangstörung")
        self.assertEqual(lx.diagnosis_text({"diagnose": None, "icd10_1": "M54.2", "icd10_2": "R52.2"}),
                         "M54.2, R52.2")
        self.assertIsNone(lx.diagnosis_text({}))

    def test_parse_recipient_json_person(self):
        r = lx.parse_recipient('[{"anrede":"Herr","name":"Ehlers Carl-Christian","plz":"24226",'
                               '"ort":"Heikendorf","strassepostfach":"Schlosskoppelweg 33"}]')
        self.assertEqual(r, {"Rechnung Anrede": "Herr", "Rechnung Nachname": "Ehlers",
                             "Rechnung Vorname": "Carl-Christian", "Rechnung Straße": "Schlosskoppelweg 33",
                             "Rechnung PLZ": "24226", "Rechnung Stadt": "Heikendorf", "Rechnung Land": "DE"})

    def test_parse_recipient_json_institution(self):
        r = lx.parse_recipient('[{"anrede":"Institution","vorname":"ZDPol Heilfürsorge","plz":"14471",'
                               '"ort":"Potsdam","strassepostfach":"An der Pirschheide 11"}]')
        self.assertEqual(r["Rechnung Firma"], "ZDPol Heilfürsorge")
        self.assertNotIn("Rechnung Nachname", r)

    def test_parse_recipient_text(self):
        r = lx.parse_recipient("Irene Gahn \nc/o Pflegeheim\nZiegenhorst 25\n23570 Lübeck")
        self.assertEqual(r["Rechnung Vorname"], "Irene")
        self.assertEqual(r["Rechnung Nachname"], "Gahn")
        self.assertEqual(r["Rechnung Straße"], "Ziegenhorst 25")
        self.assertEqual(r["Rechnung Zusatz"], "c/o Pflegeheim")
        self.assertEqual((r["Rechnung PLZ"], r["Rechnung Stadt"]), ("23570", "Lübeck"))

    def test_parse_recipient_unclear(self):
        r = lx.parse_recipient("Tochter zahlt")
        self.assertTrue(r.get("_unklar"))
        self.assertEqual(lx.parse_recipient(None), {})


class TestLemniscusExport(PatientRecordTestBase):
    def setUp(self):
        super().setUp()
        # Termin eines gelöschten Patienten (wird übersprungen, aber gezählt)
        path = os.path.join(self.folder, "events.csv")
        with open(path, encoding="utf-8") as f:
            content = f.read()
        content += ('"E4";"2026-02-01 09:00:00";"2026-02-01 09:20:00";"20";"KG";"R1";"P-GELOESCHT";'
                    '"1";NULL;NULL;NULL;NULL;NULL;NULL;NULL;NULL;NULL\n')
        with open(path, "w", encoding="utf-8") as f:
            f.write(content)
        self.out = os.path.join(self.folder, "lemniscus.xlsx")

    def export(self):
        return lx.export_lemniscus(self.folder, self.out)

    def sheets(self):
        tables, _ = lx.pr.load_export_folder(self.folder)
        return lx.build_lemniscus(tables)[0]

    # --- Format laut Vorlage -------------------------------------------------
    def test_matches_customer_template(self):
        """Blätter, Reihenfolge, Kopfzeilen und Kopf-Formatierung exakt wie die Kundenvorlage."""
        self.export()
        template = openpyxl.load_workbook(TEMPLATE)
        out = openpyxl.load_workbook(self.out)
        self.assertEqual(out.sheetnames[:3], template.sheetnames)
        self.assertEqual(out.sheetnames[3], lx.SHEET_INSURANCE)  # Zusatzblatt am Ende
        for ws in template.worksheets:
            o = out[ws.title]
            self.assertEqual([c.value for c in o[1]], [c.value for c in ws[1]], ws.title)
            for col in range(1, ws.max_column + 1):
                t, e = ws.cell(1, col), o.cell(1, col)
                self.assertEqual((e.font.name, e.font.sz, e.font.b), (t.font.name, t.font.sz, t.font.b))
                self.assertEqual(e.fill.fgColor.rgb, t.fill.fgColor.rgb, f"{ws.title} {t.value}")
        # Spaltenbreiten direkt aus dem XML (Bereiche wie min=5 max=6 berücksichtigen)
        expected, actual = _column_widths(TEMPLATE), _column_widths(self.out)
        for (sheet, col), width in expected.items():
            self.assertAlmostEqual(actual.get((sheet, col), 0), width, delta=0.2,
                                   msg=f"{sheet} Spalte {col}")

    def test_cell_types(self):
        self.export()
        wb = openpyxl.load_workbook(self.out)
        akten, notizen, termine = wb["Akten"], wb["Notizen"], wb["Termine"]
        head = {c.value: c.column for c in akten[1]}
        row = 3  # Öztürk (Adam in Zeile 2 hat ein Geburtsdatum vor 1900 -> leer)
        self.assertIsInstance(akten.cell(row, head["Nummer"]).value, int)
        self.assertIsInstance(akten.cell(row, head["Geburtsdatum"]).value, datetime.datetime)
        self.assertEqual(akten.cell(row, head["Geburtsdatum"]).number_format, "dd.mm.yyyy")
        self.assertIs(akten.cell(row, head["Firmenkontakt"]).value, False)
        self.assertIs(akten.cell(row, head["Aktiv"]).value, True)
        self.assertIsInstance(akten.cell(row, head["PLZ"]).value, str)  # führende Null bleibt
        self.assertEqual(termine["C2"].number_format, "dd.mm.yyyy hh:mm")
        self.assertIsInstance(termine["G2"].value, bool)
        self.assertIsInstance(termine["D2"].value, int)
        self.assertEqual(notizen["C2"].number_format, "dd.mm.yyyy hh:mm")
        self.assertEqual(notizen["D2"].number_format, "@")

    # --- Inhalte -------------------------------------------------------------
    def test_files(self):
        a = self.sheets()["Akten"].set_index("Nachname")
        self.assertEqual(a.loc["Adam", "Nummer"], 1)
        self.assertEqual(a.loc["Öztürk", "Nummer"], 2)
        oez = a.loc["Öztürk"]
        self.assertEqual(oez["Geschlecht"], "w")
        self.assertEqual(oez["Straße"], "Hauptstr. 5a")
        self.assertEqual(oez["PLZ"], "01067")
        self.assertEqual(oez["Land"], "DE")
        self.assertEqual(oez["Telefon Privat"], "+49351123")
        self.assertEqual(oez["Akten-Typ"], "Patient")
        self.assertEqual(oez["Status"], "Aktiv")
        self.assertTrue(pd.isna(oez["Diagnose"]) or oez["Diagnose"] is None)  # Verordnung ohne Diagnose/ICD
        adam = a.loc["Adam"]
        self.assertEqual(adam["Geschlecht"], "m")
        self.assertEqual(adam["Rechnung Nachname"], "Sohn")
        self.assertEqual(adam["Rechnung Stadt"], "Lübeck")
        self.assertTrue(pd.isna(adam["Geburtsdatum"]))  # 1890 kann Excel nicht -> leer

    def test_events(self):
        tables, _ = lx.pr.load_export_folder(self.folder)
        numbers = lx.file_numbers(tables)
        events, skipped = lx.build_events(tables, numbers)
        self.assertEqual(skipped, 1)                 # gelöschter Patient
        self.assertEqual(len(events), 2)             # Flexzeit ohne Patient fällt weg
        self.assertEqual(events["Akte Nummer"].tolist(), [2, 2])
        first, second = events.iloc[0], events.iloc[1]
        self.assertEqual(first["Beginn"], datetime.datetime(2026, 1, 2, 8, 0))
        self.assertFalse(first["Wahrgenommen"])
        self.assertIn("Nicht erschienen", first["Anmerkungen"])
        self.assertEqual(second["Terminbezeichnung"], "KG")
        self.assertEqual(second["Dauer"], 20)
        self.assertEqual(second["Raum"], 1)          # einziger Therapeut
        self.assertTrue(second["Fertig bearbeitet"])  # abgerechnet
        self.assertIn("Therapeut: Uwe Therapeut", second["Anmerkungen"])
        self.assertIn("Verordnung 152, Termin 1/6", second["Anmerkungen"])

    def test_event_diagnosis_from_prescription(self):
        path = os.path.join(self.folder, "rezepte.csv")
        with open(path, encoding="utf-8") as f:
            header, *rows = f.read().splitlines()
        write_csv(self.folder, "rezepte", [
            {"id": "Z1", "patienten_id": "P1", "rezeptnr": "152", "datum": "2025-12-20",
             "diagnose": None, "icd10_1": "M54.2", "icd10_2": None},
        ])
        tables, _ = lx.pr.load_export_folder(self.folder)
        events, _ = lx.build_events(tables, lx.file_numbers(tables))
        self.assertEqual(events["Diagnose"].tolist(), ["M54.2", "M54.2"])
        files, _ = lx.build_files(tables, lx.file_numbers(tables))
        self.assertEqual(files.set_index("Nachname").loc["Öztürk", "Diagnose"], "M54.2")

    def test_notes(self):
        n = self.sheets()["Notizen"]
        doc = n[n["Titel"] == lx.NOTE_TITLE_EVENT_DOC].iloc[0]
        self.assertEqual(doc["Akte Nummer"], 2)
        self.assertEqual(doc["Zeitpunkt"], datetime.datetime(2026, 1, 5, 10, 20))  # = Terminbeginn
        self.assertEqual(doc["Text"], "Stichwort: Befund\n\nMobilisation HWS")
        finding = n[n["Titel"] == "Befund: Fraktur"].iloc[0]
        self.assertIn("Ansicht: Muskulatur vorne (weiblich)", finding["Text"])
        questionnaire = n[n["Titel"] == "Fragebogen Anamnese"].iloc[0]
        self.assertEqual(questionnaire["Akte Nummer"], 1)
        self.assertEqual(questionnaire["Text"], "Schmerzstärke: 4\nRauchen Sie?: Ja")
        history = n[n["Titel"] == "Telefon"].iloc[0]
        self.assertEqual((history["Akte Nummer"], history["Text"]), (1, "Rückruf"))
        report = n[n["Titel"] == "Therapiebericht Verordnung 152"].iloc[0]
        self.assertEqual(report["Akte Nummer"], 2)
        # Praxis-Notiz ohne Patientenbezug fehlt
        self.assertNotIn("Praxisnotiz", " ".join(n["Text"]))

    def test_insurance_sheet(self):
        v = self.sheets()[lx.SHEET_INSURANCE].set_index("Nachname")
        self.assertTrue(v.loc["Adam", "Privatversichert"])
        self.assertTrue(v.loc["Öztürk", "Zuzahlungsbefreit"])
        self.assertEqual(v.loc["Öztürk", "Akte Nummer"], 2)

    def test_numbers_link_the_right_patient_across_sheets(self):
        s = self.sheets()
        files = s["Akten"].set_index("Nummer")
        for sheet in ("Notizen", "Termine", lx.SHEET_INSURANCE):
            col = "Akte Nummer"
            self.assertTrue(set(s[sheet][col]) <= set(files.index), sheet)
        oez_nr = files.index[files["Nachname"] == "Öztürk"][0]
        self.assertEqual(set(s["Termine"]["Akte Nummer"]), {oez_nr})

    def test_no_database_ids_and_no_formulas(self):
        import zipfile
        path = os.path.join(self.folder, "events.csv")
        with open(path, encoding="utf-8") as f:
            content = f.read().replace('"Mobilisation HWS"', '"=> deutliche Besserung"')
        with open(path, "w", encoding="utf-8") as f:
            f.write(content)
        self.export()
        tables, _ = lx.pr.load_export_folder(self.folder)
        ids = set()
        for df in tables.values():
            for col in df.columns:
                if col in ("id", "p_nr", "refid", "resource", "id_patient", "id_region") or col.endswith("_id"):
                    ids |= set(df[col].dropna().astype(str))
        wb = openpyxl.load_workbook(self.out)
        leaks = [(ws.title, c.coordinate) for ws in wb.worksheets for row in ws.iter_rows()
                 for c in row if c.value is not None and str(c.value) in ids]
        self.assertEqual(leaks, [])
        with zipfile.ZipFile(self.out) as z:
            for name in z.namelist():
                if name.startswith("xl/worksheets/"):
                    self.assertNotIn("<f>", z.read(name).decode("utf-8"))
        texts = [c.value for c in wb["Notizen"]["D"]]
        self.assertTrue(any(str(t).endswith("=> deutliche Besserung") for t in texts))

    def test_required_fields_fallbacks_and_check(self):
        """Pflichtfelder (blau in der Vorlage): Dauer aus Ende-Beginn, fehlende Bezeichnung -> "Termin",
        verbleibende Lücken werden gemeldet."""
        path = os.path.join(self.folder, "events.csv")
        with open(path, encoding="utf-8") as f:
            content = f.read()
        content = content.replace('"2026-01-05 10:40:00";"20";"KG"', '"2026-01-05 10:45:00";NULL;NULL')
        content = content.replace('"E2";"2026-01-02 08:00:00"', '"E2";"kaputt"')
        with open(path, "w", encoding="utf-8") as f:
            f.write(content)
        result = self.export()
        tables, _ = lx.pr.load_export_folder(self.folder)
        events, _ = lx.build_events(tables, lx.file_numbers(tables))
        fixed = events[events["Dauer"] == 25].iloc[0]
        self.assertEqual(fixed["Terminbezeichnung"], lx.DEFAULT_EVENT_TITLE)
        self.assertEqual(result.missing_required, {"Termine": {"Beginn": 1}})
        self.assertTrue(any("Pflichtfeld" in h and "Beginn" in h for h in result.hints))

    def test_import_rules_limits(self):
        """Grenzwerte sind erlaubt, leere Werte kein Verstoß; gemeldet wird die Excel-Zeile."""
        sheets = {
            "Akten": pd.DataFrame({"Diagnose": ["x" * 250, "x" * 251, None, "ROM < 90°"]}),
            "Termine": pd.DataFrame({"Diagnose": [None, "a > b", "ok", None, None],
                                     "Dauer": [10, 840, 9, 841, None]}),
        }
        found = [(sheet, rows) for sheet, _, rows in lx.check_import_rules(sheets)]
        self.assertEqual(found, [("Akten", [3]), ("Akten", [5]), ("Termine", [3]), ("Termine", [4, 5])])

    def test_import_rules_reported_but_not_changed(self):
        long_diagnosis = "Zustand nach OP < 6 Wochen " + "x" * 250
        write_csv(self.folder, "rezepte", [
            {"id": "Z1", "patienten_id": "P1", "rezeptnr": "152", "datum": "2025-12-20",
             "diagnose": long_diagnosis, "icd10_1": None, "icd10_2": None},
        ])
        path = os.path.join(self.folder, "events.csv")
        with open(path, encoding="utf-8") as f:
            content = f.read().replace('"2026-01-05 10:40:00";"20";"KG"', '"2026-01-05 10:40:00";"5";"KG"')
        with open(path, "w", encoding="utf-8") as f:
            f.write(content)
        result = self.export()
        wb = openpyxl.load_workbook(self.out)
        dauer = [r for s, p, r in result.rule_violations if p.startswith("Dauer")][0]
        self.assertEqual([wb["Termine"].cell(r, 4).value for r in dauer], [5])  # Zeilennummer stimmt
        akten = [r for s, p, r in result.rule_violations if s == "Akten"]
        self.assertEqual(len(akten), 2)  # zu lang + Sonderzeichen
        self.assertEqual(wb["Akten"].cell(akten[0][0], 11).value, long_diagnosis)  # unverändert
        self.assertTrue(any("Dauer nicht zwischen 10 und 840" in h for h in result.hints))

    def test_import_rule_hint_is_shortened(self):
        result = lx.LemniscusResult("x.xlsx", rule_violations=[("Termine", "Problem", list(range(2, 17)))])
        self.assertIn("15x Problem", result.hints[0])
        self.assertIn("10, 11 und 5 weitere", result.hints[0])

    def test_result_hints(self):
        result = self.export()
        self.assertEqual(result.sheet_counts["Termine"], 2)
        self.assertEqual(result.skipped_events, 1)
        self.assertTrue(any("übersprungen" in h for h in result.hints))


class TestProtocol(PatientRecordTestBase):
    """Protokolldatei: jede Auffälligkeit einzeln, mit Fundstelle im Export."""

    def setUp(self):
        super().setUp()
        self.out = os.path.join(self.folder, "lemniscus.xlsx")

    def change(self, table, row_id, **values):
        """Ändert Felder eines Datensatzes (neue Spalten werden ergänzt)."""
        path = os.path.join(self.folder, f"{table}.csv")
        df = pd.read_csv(path, sep=";", dtype=str)
        for column, value in values.items():
            if column not in df:
                df[column] = None
            df[column] = df[column].astype(object)
            df.loc[df["id"] == row_id, column] = value
        df.to_csv(path, sep=";", index=False)

    def export(self):
        self.result = lx.export_lemniscus(self.folder, self.out)
        self.workbook = openpyxl.load_workbook(self.out)
        return {name: pd.read_excel(self.result.protocol_path, sheet_name=name, dtype=object)
                for name in (protocol.SHEET_REVIEW, protocol.SHEET_INFO)}

    def find(self, df, sheet, field, source_id):
        found = df[(df["Blatt"] == sheet) & (df["Feld"] == field) & (df["Quell-ID"] == source_id)]
        self.assertEqual(len(found), 1, f"{sheet}/{field}/{source_id}: {len(found)} Treffer")
        return found.iloc[0]

    def exported(self, entry, column):
        """Wert der Exportdatei an der im Protokoll genannten Stelle."""
        ws = self.workbook[entry["Blatt"]]
        col = next(c.column for c in ws[1] if c.value == column)
        return ws.cell(entry["Excel-Zeile"], col).value

    def test_file_next_to_export(self):
        self.export()
        self.assertEqual(self.result.protocol_path, os.path.join(self.folder, "lemniscus_Protokoll.xlsx"))
        wb = openpyxl.load_workbook(self.result.protocol_path)
        self.assertEqual(wb.sheetnames, ["Übersicht", "Prüfliste", "Räume", "Parallele Termine", "Zur Kenntnis"])
        self.assertEqual([c.value for c in wb["Prüfliste"][1]], protocol.COLUMNS)
        self.assertTrue(any("lemniscus_Protokoll.xlsx" in h for h in self.result.hints))
        self.assertEqual(self.result.review_count, wb["Prüfliste"].max_row - 1)

    def test_patient_fields(self):
        self.change("patienten", "P1", p_anrede="Divers", p_telge="nur abends", p_handy="880332",
                    p_plz="1010", p_street="Weg 17", p_hausnummer="7")
        self.change("patienten", "P2", p_birth="24.12.1950")
        frames = self.export()
        review, info = frames[protocol.SHEET_REVIEW], frames[protocol.SHEET_INFO]
        for field in ("Geschlecht", "Telefon Büro", "Telefon Mobil", "Land", "Straße"):
            entry = self.find(review, "Akten", field, "P1")
            self.assertEqual((entry["Nachname"], entry["Akte Nummer"]), ("Öztürk", 2))
            self.assertEqual(self.exported(entry, "Nachname"), "Öztürk")
        self.assertIn("Datumsformat", self.find(review, "Akten", "Geburtsdatum", "P2")["Hinweis"])
        phone = self.find(info, "Akten", "Telefon Privat", "P1")  # planmäßig -> nicht in der Prüfliste
        self.assertEqual((phone["Originalwert"], phone["Wert im Export"]), ("0351 123", "+49351123"))

    def test_birth_date_before_1900(self):
        entry = self.find(self.export()[protocol.SHEET_REVIEW], "Akten", "Geburtsdatum", "P2")
        self.assertEqual((entry["Art"], entry["Originalwert"]), (protocol.ERROR, "1890-12-24"))
        self.assertIsNone(self.exported(entry, "Geburtsdatum"))

    def test_event_fields_point_to_the_right_row(self):
        self.change("events", "E1", title=None, duration="20.5", wahrgenommen="vielleicht", resource="R9")
        self.change("events", "E2", start="kaputt", duration=None)
        review = self.export()[protocol.SHEET_REVIEW]
        self.assertEqual(self.find(review, "Termine", "Terminbezeichnung", "E1")["Wert im Export"], "Termin")
        entry = self.find(review, "Termine", "Dauer", "E1")
        self.assertEqual((entry["Originalwert"], self.exported(entry, "Dauer")), ("20.5", 20))
        self.find(review, "Termine", "Wahrgenommen", "E1")
        self.find(review, "Termine", "Anmerkungen (Therapeut)", "E1")
        start = self.find(review, "Termine", "Beginn", "E2")  # nur ein Eintrag trotz leerem Pflichtfeld
        self.assertEqual((start["Art"], start["Originalwert"]), (protocol.ERROR, "kaputt"))
        self.assertIsNone(self.exported(start, "Beginn"))
        self.assertIn("Pflichtfeld", self.find(review, "Termine", "Dauer", "E2")["Hinweis"])

    def test_import_rules_and_prescription_links(self):
        write_csv(self.folder, "rezepte", [
            {"id": "Z1", "patienten_id": "P1", "rezeptnr": "152", "datum": "2025-12-20",
             "diagnose": "ROM < 90", "icd10_1": None, "icd10_2": None},
            {"id": "Z2", "patienten_id": "P1", "rezeptnr": "153", "datum": "2025-12-01",
             "diagnose": None, "icd10_1": "M54.2", "icd10_2": None}])
        write_csv(self.folder, "rezepte_events", [
            {"id": "1", "patienten_id": "P1", "events_id": "E1", "rezepte_id": "Z1"},
            {"id": "2", "patienten_id": "P1", "events_id": "E1", "rezepte_id": "Z2"},
            {"id": "3", "patienten_id": "P1", "events_id": "E2", "rezepte_id": "Z-FEHLT"}])
        review = self.export()[protocol.SHEET_REVIEW]
        hints = review[(review["Blatt"] == "Termine") & (review["Quell-ID"] == "E1")]["Hinweis"].tolist()
        self.assertEqual(len(hints), 2)
        self.assertTrue(any("unzulässigem Zeichen" in h for h in hints))
        self.assertTrue(any("2 Verordnungen" in h for h in hints))
        self.assertIn("nicht im Export", self.find(review, "Termine", "Diagnose", "E2")["Hinweis"])
        self.assertEqual(self.exported(self.find(review, "Akten", "Diagnose", "P1"), "Diagnose"), "ROM < 90")

    def test_skipped_entries(self):
        self.change("events", "E1", patient_id="P-GELOESCHT")
        self.change("history", "N1", refid="P-GELOESCHT")
        frames = self.export()
        review, info = frames[protocol.SHEET_REVIEW], frames[protocol.SHEET_INFO]
        skipped = review[review["Art"] == protocol.SKIPPED]
        self.assertEqual(sorted(zip(skipped["Blatt"], skipped["Quell-ID"])),
                         [("Notizen", "E1"), ("Notizen", "N1"), ("Termine", "E1")])
        self.assertTrue(skipped["Excel-Zeile"].isna().all())
        self.assertIn("05.01.2026 10:20 KG", skipped["Eintrag"].tolist())
        # Blocker und Praxisnotizen sind planmäßig nicht enthalten
        self.assertEqual(sorted(info[info["Art"] == protocol.SKIPPED]["Quell-ID"]), ["E3", "N2"])

    def test_notes(self):
        self.change("kartei_content", "C1", content="weiß nicht")
        self.change("kartei_content", "C2", kartei_property_id="Q-FEHLT")
        review = self.export()[protocol.SHEET_REVIEW]
        truncated = self.find(review, "Notizen", "Text", "Z1")  # Therapiebericht mit 40.000 Zeichen
        self.assertIn("40000 Zeichen", truncated["Hinweis"])
        self.assertTrue(self.exported(truncated, "Text").endswith(lx.table_io.TRUNCATION_NOTE))
        self.assertIn("Frage nicht im Export", self.find(review, "Notizen", "Text", "H1")["Hinweis"])
        self.find(review, "Notizen", "Text (Frage „Rauchen Sie?“)", "H1")

    def test_recipient_issues(self):
        def issues(value):
            parsed = lx.parse_recipient(value)
            unclear = parsed.pop("_unklar", False)
            return " ".join(lx._recipient_issues(value, parsed, unclear))
        address = '"plz":"1","ort":"X","strassepostfach":"Y 1"'
        person = '{"anrede":"Herr","name":"Muster Max",' + address + '}'
        self.assertEqual(issues(f"[{person}]"), "")
        self.assertEqual(issues("Max Muster\nWeg 1\n12345 Ort"), "")
        self.assertIn("2 Empfänger", issues(f"[{person},{person}]"))
        self.assertIn("nicht eindeutig", issues(person.replace("Muster Max", "von Muster Max")))
        self.assertIn("als Firma", issues(person.replace("Herr", "Familie")))
        self.assertIn("nicht lesbar", issues('[{"name":'))
        self.assertIn("Adresse nicht erkannt", issues("Tochter zahlt"))
        self.assertIn("keine Rechnungsdaten", issues("[{}]"))

    def test_one_room_per_therapist(self):
        """Gleichzeitige Termine verschiedener Therapeuten liegen in verschiedenen Räumen."""
        write_csv(self.folder, "resources", [{"id": "R1", "name": "Uwe"}, {"id": "R2", "name": "Anna"},
                                             {"id": "R3", "name": "Ohne Termine"}])
        same = dict(start="2026-01-05 10:20:00", end="2026-01-05 10:40:00")
        self.change("events", "E2", resource="R2", **same)
        review = self.export()[protocol.SHEET_REVIEW]
        self.assertEqual(self.result.rooms, {1: "Anna", 2: "Uwe"})
        ws = self.workbook["Termine"]
        rooms = {ws.cell(r, 9).value.split("Therapeut: ")[1].split("\n")[0]: ws.cell(r, 6).value for r in (2, 3)}
        self.assertEqual(rooms, {"Anna": 1, "Uwe": 2})
        self.assertNotIn("Raum", review["Feld"].tolist())
        self.assertTrue(any("Raum 1 = Anna; Raum 2 = Uwe" in h for h in self.result.hints))
        sheet = pd.read_excel(self.result.protocol_path, sheet_name=protocol.SHEET_ROOMS)
        self.assertEqual(list(zip(sheet["Raum"], sheet["Therapeut"], sheet["Anzahl Termine"])),
                         [(1, "Anna", 1), (2, "Uwe", 1)])

    def parallel(self):
        return pd.read_excel(self.result.protocol_path, sheet_name=protocol.SHEET_PARALLEL, dtype=object)

    def test_same_patient_is_merged(self):
        """KG + Wärme zur selben Zeit: ein Termin, kein Ausweichraum, Einzeltermine in den Anmerkungen."""
        self.change("events", "E2", start="2026-01-05 10:30:00", end="2026-01-05 11:00:00", duration="30",
                    title="Wärme")
        frames = self.export()
        ws = self.workbook["Termine"]
        self.assertEqual(ws.max_row, 2)
        row = [c.value for c in ws[2]]
        self.assertEqual((row[1], row[2], row[3], row[5]),
                         ("Wärme + KG", datetime.datetime(2026, 1, 5, 10, 20), 40, 1))
        self.assertIn("10:30\u201311:00 Wärme (Wahrgenommen: nein, Fertig bearbeitet: nein)", row[8])
        self.assertIn("Nicht erschienen", row[8])
        self.assertTrue(row[6])
        self.assertFalse(row[7])  # nur fertig, wenn alle Teile abgerechnet sind
        review = frames[protocol.SHEET_REVIEW]  # Status war unterschiedlich -> prüfen
        entry = review[review["Hinweis"].str.contains("zusammengefasst")].iloc[0]
        self.assertEqual(entry["Excel-Zeile"], 2)
        parallel = self.parallel()
        self.assertEqual(parallel["Quell-ID"].tolist(), ["E1", "E2"])
        self.assertEqual(set(parallel["Lösung"]), {"Zusammengefasst"})
        self.assertEqual(set(parallel["Excel-Zeile"]), {2})

    def test_shorter_service_within_longest_appointment(self):
        """Kürzere Leistung innerhalb des längsten Termins: genau ein Eintrag mit dessen Zeiten."""
        self.change("events", "E1", start="2026-01-05 14:15:00", end="2026-01-05 14:40:00", duration="25",
                    title="Wärme", wahrgenommen="1", abgerechnet="t")
        self.change("events", "E2", start="2026-01-05 14:00:00", end="2026-01-05 14:50:00", duration="50",
                    title="Behandlung", wahrgenommen="1", nicht_wahrgenommen=None, abgerechnet="t")
        frames = self.export()
        ws = self.workbook["Termine"]
        self.assertEqual(ws.max_row, 2)
        row = [c.value for c in ws[2]]
        self.assertEqual((row[1], row[2], row[3]), ("Behandlung + Wärme", datetime.datetime(2026, 1, 5, 14, 0), 50))
        self.assertIn("14:15\u201314:40 Wärme", row[8])
        hints = frames[protocol.SHEET_REVIEW]["Hinweis"].astype(str)
        self.assertFalse(hints.str.contains("zusammengefasst").any())  # eindeutig -> nur "Zur Kenntnis"

    def test_partial_overlap_keeps_whole_time_and_longest_title_first(self):
        self.change("events", "E1", start="2026-01-05 14:00:00", end="2026-01-05 14:20:00", title="Wärme",
                    wahrgenommen="1", abgerechnet="t")
        self.change("events", "E2", start="2026-01-05 14:10:00", end="2026-01-05 14:50:00", duration="40",
                    title="Behandlung", wahrgenommen="1", nicht_wahrgenommen=None, abgerechnet="t")
        review = self.export()[protocol.SHEET_REVIEW]
        row = [c.value for c in self.workbook["Termine"][2]]
        self.assertEqual((row[1], row[2], row[3]), ("Behandlung + Wärme", datetime.datetime(2026, 1, 5, 14, 0), 50))
        self.assertTrue(review["Hinweis"].astype(str).str.contains("nur teilweise").any())

    def test_merged_services_survive_title_and_diagnosis_limits(self):
        """Gekürzte Bezeichnung/Diagnose: alle Angaben stehen vollständig in den Anmerkungen."""
        long_title, texts = "Manuelle Therapie mit ausführlicher Bezeichnung", ("a" * 200, "b" * 200)
        write_csv(self.folder, "rezepte", [
            {"id": f"Z{i}", "patienten_id": "P1", "rezeptnr": f"15{i}", "datum": "2025-12-20", "diagnose": text,
             "icd10_1": None, "icd10_2": None} for i, text in enumerate(texts)])
        write_csv(self.folder, "rezepte_events", [
            {"id": "1", "patienten_id": "P1", "events_id": "E1", "rezepte_id": "Z0"},
            {"id": "2", "patienten_id": "P1", "events_id": "E2", "rezepte_id": "Z1"}])
        self.change("events", "E1", title=long_title)
        self.change("events", "E2", start="2026-01-05 10:20:00", end="2026-01-05 10:40:00", title="Heiße Rolle")
        self.export()
        row = [c.value for c in self.workbook["Termine"][2]]
        self.assertLessEqual(len(row[1]), 50)
        self.assertLessEqual(len(row[4]), 250)
        for text in (long_title, "Heiße Rolle", *texts):
            self.assertIn(text, row[8])

    def test_different_patients_use_spare_room(self):
        """Verschiedene Patienten: der abgesagte Termin weicht aus, das Protokoll nennt den Partner."""
        self.change("events", "E1", abgesagt="1")
        self.change("events", "E2", patient_id="P2", start="2026-01-05 10:30:00", end="2026-01-05 10:50:00")
        entry = self.find(self.export()[protocol.SHEET_REVIEW], "Termine", "Raum", "E1")
        self.assertEqual((entry["Art"], entry["Originalwert"], self.exported(entry, "Raum")),
                         (protocol.ADJUSTED, "1", 2))
        self.assertIn("Akte 1, 05.01.2026 10:30\u201310:50 KG", entry["Hinweis"])
        self.assertEqual(self.parallel()["Lösung"].tolist(), ["Ausweichraum", "Unverändert"])
        rooms = pd.read_excel(self.result.protocol_path, sheet_name=protocol.SHEET_ROOMS)
        self.assertEqual(rooms["Therapeut"].tolist(), ["Uwe Therapeut", "Ausweichraum"])

    def test_back_to_back_is_no_overlap(self):
        self.change("events", "E2", start="2026-01-05 10:40:00", end="2026-01-05 11:00:00")
        self.export()
        self.assertEqual(self.workbook["Termine"].max_row, 3)
        self.assertTrue(self.parallel().empty)

    def write_therapists(self, count, events):
        """count Therapeuten R0..; events: (ID, Therapeut, Patient, Beginn, Dauer)."""
        write_csv(self.folder, "resources", [{"id": f"R{i}", "name": f"Name {i}"} for i in range(count)])
        write_csv(self.folder, "events", [
            {"id": i, "start": f"2026-01-05 {start}:00", "duration": str(duration), "title": "KG",
             "resource": resource, "patient_id": patient, "dokumentation": f"Doku {i}"}
            for i, resource, patient, start, duration in events])

    def assert_no_overlaps(self, path):
        df = pd.read_excel(path, sheet_name="Termine").sort_values(["Raum", "Beginn"])
        end = (df["Beginn"] + pd.to_timedelta(df["Dauer"], unit="m")).groupby(df["Raum"]).shift()
        self.assertFalse((df["Beginn"] < end).any())
        return df

    def test_two_variants_when_all_rooms_are_taken(self):
        """8 Therapeuten, Überschneidung bei Name 0: A nutzt einen fremden freien Raum, B lässt weg."""
        events = [(f"T{i}", f"R{i}", "P1", f"{8 + i:02d}:00", 30) for i in range(8)]
        self.write_therapists(8, events + [("X", "R0", "P2", "08:10", 30)])
        result = lx.export_lemniscus(self.folder, self.out)
        self.assertEqual([os.path.basename(p) for p in result.saved_paths],
                         ["lemniscus_Variante_A_anderer_Raum.xlsx", "lemniscus_Variante_B_Termine_weggelassen.xlsx"])
        self.assertFalse(os.path.exists(self.out))
        self.assertEqual([(f.sheet_counts["Termine"], f.affected_events) for f in result.files], [(9, 1), (8, 1)])
        moved = self.assert_no_overlaps(result.saved_paths[0]).set_index("Akte Nummer").loc[1]
        self.assertEqual(moved["Raum"], 2)
        self.assertIn("gehört zu Name 0", moved["Anmerkungen"])
        dropped = self.assert_no_overlaps(result.saved_paths[1])
        self.assertNotIn(1, dropped["Akte Nummer"].tolist())
        self.assertFalse(dropped["Anmerkungen"].astype(str).str.contains("ACHTUNG").any())
        # Dokumentation des weggelassenen Termins bleibt erhalten
        notes = pd.read_excel(result.saved_paths[1], sheet_name="Notizen")
        self.assertTrue(notes["Text"].str.contains("Doku X").any())
        for path, kind, solution in zip(result.saved_paths, (protocol.ADJUSTED, protocol.SKIPPED),
                                        ("Raum eines anderen Therapeuten", "Nicht exportiert")):
            book = pd.read_excel(protocol.protocol_path(path), sheet_name=None, dtype=object)
            self.assertEqual(self.find(book[protocol.SHEET_REVIEW], "Termine", "Raum", "X")["Art"], kind)
            parallel = book[protocol.SHEET_PARALLEL].set_index("Quell-ID")["Lösung"].to_dict()
            self.assertEqual(parallel, {"T0": "Unverändert", "X": solution})
            self.assertTrue(book["Übersicht"]["Angabe"].astype(str).str.startswith("Variante ").any())
        self.assertTrue(any(h.startswith("Variante B") for h in result.hints))

    def test_displaced_event_never_blocks_a_colleague(self):
        """Der fremde Raum muss auch gegenüber späteren Terminen des Kollegen frei sein."""
        events = [(f"T{i}", f"R{i}", "P1", f"{8 + i:02d}:00", 30) for i in range(8)]
        events += [("X", "R0", "P2", "08:10", 60), ("Y", "R1", "P1", "08:40", 20)]
        self.write_therapists(8, events)
        result = lx.export_lemniscus(self.folder, self.out)
        df = self.assert_no_overlaps(result.saved_paths[0])
        self.assertEqual(df[df["Akte Nummer"] == 1]["Raum"].tolist(), [3])
        self.assertEqual(len(df[df["Raum"] == 2]), 2)

    def test_more_therapists_than_rooms(self):
        """Mehr als 8 Kalender: Raum 8 wird geteilt; ohne freien Raum fehlt der Termin auch in Variante A."""
        self.write_therapists(9, [(f"T{i}", f"R{i}", "P1", "10:00", 30) for i in range(9)])
        result = lx.export_lemniscus(self.folder, self.out)
        self.assertEqual(result.rooms[8], "Name 7, Name 8")
        for path in result.saved_paths:
            self.assertEqual(sorted(self.assert_no_overlaps(path)["Raum"]), list(range(1, 9)))

    def test_event_without_therapist_gets_own_room(self):
        self.change("events", "E1", resource=None)
        self.export()
        self.assertEqual(self.result.rooms, {1: "Uwe Therapeut", 2: "ohne Therapeut"})

    def test_length_limits(self):
        phone, title = "0351 1234 (Tochter), 0172 999888 nur abends", "Krankengymnastik " * 5
        self.change("patienten", "P1", p_tel=phone, p_telge="bitte immer nur per E-Mail kontaktieren")
        self.change("events", "E1", title=title)
        review = self.export()[protocol.SHEET_REVIEW]
        entry = self.find(review, "Akten", "Telefon Privat", "P1")
        self.assertEqual(self.exported(entry, "Telefon Privat"), "+493511234")
        self.assertIn(phone, self.exported(entry, "Anmerkungen"))
        self.assertIsNone(self.exported(self.find(review, "Akten", "Telefon Büro", "P1"), "Telefon Büro"))
        entry = self.find(review, "Termine", "Terminbezeichnung", "E1")
        self.assertLessEqual(len(self.exported(entry, "Terminbezeichnung")), 50)
        self.assertIn(title.strip(), self.exported(entry, "Anmerkungen"))

    def test_locked_file_writes_nothing(self):
        """Ist das alte Protokoll noch geöffnet, bleibt auch der Export unverändert."""
        from unittest.mock import patch
        self.export()
        before = os.path.getmtime(self.out)
        real_open = open

        def locked(path, *args, **kwargs):
            if str(path).endswith("_Protokoll.xlsx"):
                raise PermissionError(13, "Permission denied", path)
            return real_open(path, *args, **kwargs)
        with patch("builtins.open", locked), self.assertRaises(PermissionError) as ctx:
            lx.export_lemniscus(self.folder, self.out)
        self.assertTrue(ctx.exception.filename.endswith("_Protokoll.xlsx"))
        self.assertEqual(os.path.getmtime(self.out), before)


if __name__ == "__main__":
    unittest.main()
