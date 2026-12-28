# Datenbank Export Merger 📊✨

Ein benutzerfreundliches Python-Tool mit grafischer Oberfläche (Tkinter), um zwei Tabellen (CSV- oder Excel-Daten) intelligent über Primärschlüssel miteinander zu verknüpfen, Spalten flexibel zu filtern, per Drag-and-Drop zu sortieren und vor dem Export umzubenennen.

---

## 🎯 Einsatzzweck

Beim Arbeiten mit Datenbank-Exporten steht man oft vor dem Problem, dass Daten über mehrere Berichte oder Tabellen verteilt sind (z. B. Kundendaten in Tabelle A, Bestellungen in Tabelle B).

Dieses Tool wurde entwickelt, um **ohne SQL- oder Programmierkenntnisse** und **ohne aufgeblähte Tabellenkalkulationsprogramme**:

* Zwei Datenexporte schnell und präzise über Schlüsselspalten zu verknüpfen (Join).
* Nur die Spalten auszuwählen, die für den finalen Bericht wirklich relevant sind.
* Die finale Reihenfolge der Spalten intuitiv festzulegen.
* Kryptische Datenbank-Spaltennamen vor dem Speichern in "schöne", lesbare Bezeichner umzubenennen.

---

## 🚀 Funktionen

* **Format-Flexibilität:** Unterstützt das Einlesen und Schreiben von `.csv`, `.xlsx` und `.xls` Dateien.
* **Intelligenter CSV-Import:** Erkennt Trennzeichen (`;`, `,`, `\t`) automatisch.
* **Visuelle Schlüsselwahl:** Primärschlüssel werden einfach per **Rechtsklick** in den Spaltenlisten definiert.
* **Flexible Join-Typen:** Unterstützt *Left Join*, *Right Join*, *Inner Join* und *Outer Join* inklusive Live-Erklärung in der Oberfläche.
* **Drag-and-Drop Sortierung:** Die finale Export-Reihenfolge der Spalten kann per Maus verschoben werden.
* **Interaktiver Umbenennen-Dialog:** Vor dem Speichern öffnet sich ein scrollbares Fenster, in dem alle gewählten Spalten manuell umbenannt werden können.
* **Erweiterter Excel-Export:** Beim Speichern als `.xlsx` werden Spaltenbreiten automatisch an den Inhalt angepasst, lange Texte umgebrochen, Überschriften fett formatiert und ein Filter gesetzt.
* **Text-sicheres Einlesen:** Alle Werte bleiben Text – führende Nullen (PLZ, Telefon, IDs) gehen nicht verloren. Kodierung (UTF-8 / Windows-1252) wird automatisch erkannt.
* **Patientenakte:** Über den Button *„Patientenakte erstellen …“* wird aus dem Ordner mit **allen** CSV-Tabellen einer Instanz eine fertige Excel-Arbeitsmappe erzeugt (siehe unten).
* **Patientenübersicht:** Der Button *„Patientenübersicht (ohne IDs) erstellen …“* erzeugt eine schlanke Arbeitsmappe ganz ohne Datenbank-IDs (siehe unten).
* **Lemniscus Export:** Der Button *„Lemniscus Export …“* überführt die Daten in das Importformat der Kundenvorlage (siehe unten).

---

## 🗂️ Patientenakte-Export

Erzeugt ohne manuelles Verknüpfen eine Arbeitsmappe mit einem Blatt je Thema. Jedes Blatt beginnt mit *Patienten-Nr, Nachname, Vorname, Geburtsdatum* und ist nach Patient sortiert:

| Blatt | Quelle(n) |
| --- | --- |
| Übersicht | Erstellungszeitpunkt, Anzahl Einträge, Datenschutzhinweis |
| Patienten | `patienten` |
| Mögliche Dubletten | `patienten` (+ Termine/Verordnungen/Dokumente je Datensatz als Entscheidungshilfe) |
| Termine & Dokumentation | `events`, `resources`, `rezepte_events`, `rezepte` |
| Verordnungen | `rezepte`, `rezepte_events` |
| Befunde (Körperschema) | `anatomy_patienten`, `anatomy` |
| Fragebogen &lt;Name&gt; | `kartei_history`, `kartei_content`, `pat_property`, `kartei` (eine Spalte je Frage) |
| Notizen | `history` |
| Dokumente | `files` (nur Liste – die Dateien selbst sind nicht enthalten) |

**Dubletten-Regeln** (Namen normalisiert: Groß-/Kleinschreibung, Leer-/Bindestriche, Umlaute und Akzente egal). Zusammenhängende Treffer bilden eine Gruppe:

1. Name, Vorname und Geburtsdatum gleich
2. Gleiches Geburtsdatum, ähnlicher Name (Ähnlichkeit ≥ 85 %, auch vertauschte Vor-/Nachnamen)
3. Gleiche Versichertennummer (Platzhalter wie `0000000000` werden ignoriert)
4. Name und Vorname gleich, anderes Geburtsdatum

Nur `patienten.csv` ist Pflicht; fehlt eine andere Tabelle, entfällt das betreffende Blatt.

> ⚠️ Die Arbeitsmappe enthält Gesundheitsdaten (Art. 9 DSGVO) und darf nur verschlüsselt weitergegeben werden.

---

## 📋 Patientenübersicht (ohne IDs)

Gleiche Quelle (Ordner mit allen CSV-Tabellen), aber nur drei Blätter und **keine Datenbank-IDs**. Patienten werden über eine **laufende Nr.** (1, 2, 3 … nach Name sortiert) referenziert, die nur innerhalb der Datei gilt:

| Blatt | Inhalt |
| --- | --- |
| Übersicht | Erstellungszeitpunkt, Anzahl Einträge, Datenschutz- und Navigationshinweis |
| Patienten | Lfd. Nr., persönliche Daten, Anschrift, Kontakt, Versicherung, Angelegt am, Letzter Termin, **Anzahl Termine / Verordnungen / Rechnungen** (ohne stornierte) |
| Mögliche Dubletten | wie in der Patientenakte, mit Lfd. Nr. statt Patienten-Nr. |
| Termine & Dokumentation | alle Termine je Patient mit lesbaren Eigenschaften und Dokumentation |

Die Lfd. Nr. ist **anklickbar**: Patienten → erster Termin, Termine/Dubletten → Patientenzeile. Nach dem Umsortieren eines Blatts können Links auf falsche Zeilen zeigen; nach „Lfd. Nr.“ (und Datum) sortieren stellt die Ordnung wieder her.

Technisch nutzen beide Exporte dieselbe Pipeline mit zwei Profilen (`PROFILE_RECORD`, `PROFILE_OVERVIEW` in `patient_record_export.py`). Idee und Abwägungen: [`docs/ideas/patientenuebersicht.md`](docs/ideas/patientenuebersicht.md).

---

## 🔄 Lemniscus Export

Überführt den Ordner mit allen CSV-Tabellen in das Importformat der Kundenvorlage (`tests/fixtures/lemniscus/akten-vorlage.xlsx`): Blätter, Spalten, Reihenfolge, Kopf-Formatierung, Spaltenbreiten und Zelltypen (Wahrheitswerte, `dd.mm.yyyy`, `dd.mm.yyyy hh:mm`, Text) wie in der Vorlage. Blau hinterlegte Kopfzellen der Vorlage gelten als Pflichtfelder; leere Pflichtfelder werden nach dem Export gemeldet. Ebenso gemeldet (mit Excel-Zeile, aber nicht verändert) werden Diagnosen über 250 Zeichen oder mit `<`/`>` sowie Termindauern außerhalb von 10–840 Minuten.

| Blatt | Quelle | Zuordnung |
| --- | --- | --- |
| Akten | `patienten`, `rezepte` | Nummer = laufende Nr. (alphabetisch), Geschlecht aus Anrede (Herr → m, Frau → w), Straße + Hausnummer, Land `DE`, Telefon im Format `+49…`, Diagnose = neueste Verordnung (Diagnosetext, sonst ICD-10), Aktiv/Status = aktiv, Rechnung-Spalten aus dem abweichenden Rechnungsempfänger (Freitext oder JSON) |
| Notizen | `events`, `history`, `anatomy_patienten`, `rezepte`, `kartei_*` | Termindokumentation (Zeitpunkt = Terminbeginn), Notizen, Befunde (Körperschema), Therapieberichte, Fragebögen („Frage: Antwort“) |
| Termine | `events`, `resources`, `rezepte_events`, `rezepte` | Bezeichnung, Beginn, Dauer, Diagnose der zugeordneten Verordnung, Raum = eigener Raum je Therapeut (siehe unten), Wahrgenommen, Fertig bearbeitet = abgerechnet, Anmerkungen (Abgesagt/Nicht erschienen/Hausbesuch, Therapeut, Verordnung + Termin der Serie, Bemerkung) |
| Versicherung *(Zusatzblatt)* | `patienten` | Krankenkasse, IK, Versichertennummer, -status, privat, zuzahlungsbefreit (bis) |

**Räume:** Lemniscus kennt die Räume 1–8 und nimmt je Raum und Zeitpunkt nur einen Termin an. Jeder Therapeut (`events.resource`) mit exportierten Terminen bekommt daher einen eigenen Raum, alphabetisch nummeriert; die Zuordnung steht in der Erfolgsmeldung und auf dem Blatt „Räume“ des Protokolls. Gleichzeitige oder überlappende Termine desselben Patienten beim selben Therapeuten (z. B. „KG“ + „Wärme“) werden zu einem Kalendereintrag zusammengefasst. Maßgeblich ist der längste Termin, seine Bezeichnung steht vorn; alle Einzelleistungen stehen mit Uhrzeit in den Anmerkungen. Überschneiden sich die Termine nur teilweise, reicht der Eintrag vom frühesten Beginn bis zum spätesten Ende und steht in der Prüfliste. Überschneiden sich Termine verschiedener Patienten, weicht einer davon (abgesagte zuerst) in einen Raum aus, der keinem Therapeuten gehört. Bei mehr als 8 Therapeuten teilen sich die mit den wenigsten Terminen Raum 8.

**Varianten:** Ist dafür kein Raum ohne Therapeut frei, entstehen statt einer Datei zwei, jeweils mit eigenem Protokoll (vorhandene Dateien gleichen Namens werden ersetzt):

| Datei | Umgang mit den verbleibenden Überschneidungen |
| --- | --- |
| `<Exportname>_Variante_A_anderer_Raum.xlsx` | Der Termin liegt im gerade freien Raum eines anderen Therapeuten, der richtige Therapeut steht in den Anmerkungen. Nur wenn kein Raum frei ist, fehlt der Termin. |
| `<Exportname>_Variante_B_Termine_weggelassen.xlsx` | Der Termin fehlt und steht nur im Protokoll (Blätter „Prüfliste“ und „Parallele Termine“). Seine Dokumentation bleibt als Notiz erhalten. |

**Feldlängen:** Telefonangaben über 30 Zeichen werden auf die erste erkannte Nummer reduziert, Terminbezeichnungen über 50 Zeichen gekürzt. Der vollständige Text steht jeweils in den Anmerkungen, die Anpassung im Protokoll.

**Protokolldatei:** Neben dem Export entsteht immer `<Exportname>_Protokoll.xlsx` (eine vorhandene Datei gleichen Namens wird ersetzt). Jede Auffälligkeit steht in einer eigenen Zeile mit Art (Fehler, Anpassung, Nicht übernommen), Blatt, Excel-Zeile, Patient, Feld, Hinweis, Originalwert, Wert im Export und Quell-ID:

| Blatt | Inhalt |
| --- | --- |
| Übersicht | Anzahl Einträge, Legende, fest gesetzte Werte |
| Prüfliste | Alles, was manuell geprüft werden sollte (z. B. nicht lesbare Daten, leere Pflichtfelder, verletzte Importregeln, nicht erkannte Telefonnummern, gekürzte Texte, übersprungene Einträge) |
| Räume | Welcher Raum zu welchem Therapeuten gehört, mit Anzahl Termine |
| Parallele Termine | Alle parallelen Termine je Therapeut, gruppiert, mit Lösung und Erklärung |
| Zur Kenntnis | Planmäßige Umwandlungen und Auslassungen (z. B. Telefonformat, ICD-10 statt Diagnosetext, Termine ohne Patient) |

> ⚠️ Auch das Protokoll enthält Gesundheitsdaten und Datenbank-IDs. Es ist nur für die interne Prüfung gedacht.

Nicht übernommen: Termine ohne Patient (z. B. „Flexzeit“), Termine gelöschter Patienten (werden gezählt und gemeldet), Dokumente/Dateien, Rechnungen. Leer bleiben mangels Quelle: Titel, Beruf, Firma, Fax, LKF.

---

## 🛠️ Projektstruktur

Das Projekt ist modular nach modernen Python-Standards aufgebaut:

```text
py_table_merger/
├── src/
│   ├── constants.py            # Zentrale Design- und Konfigurationswerte
│   ├── table_io.py             # Einlesen (CSV/Excel) und formatierter Excel-Export
│   ├── patient_record/
│   │   └── patient_record_export.py  # Exporte "Patientenakte" und "Patientenübersicht"
│   ├── lemniscus/
│   │   ├── lemniscus_export.py       # Export "Lemniscus" (Importformat der Kundenvorlage)
│   │   └── protocol.py               # Prüfprotokoll zum Lemniscus-Export
│   └── table_merger/
│       ├── __init__.py
│       └── py_table_merger.py  # Hauptanwendung (GUI & Logik)
├── tests/
│   ├── test_py_table_merger.py      # Tests Merger-GUI & Merge-Logik
│   ├── test_patient_record_export.py # Tests Patientenakte & -übersicht
│   ├── test_lemniscus_export.py      # Tests Lemniscus-Export
│   └── fixtures/lemniscus/           # Kundenvorlage (nur Kopfzeilen)
└── README.md                   # Projektdokumentation
