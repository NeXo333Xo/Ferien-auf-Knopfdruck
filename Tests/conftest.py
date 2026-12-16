"""Gemeinsame Hilfsfunktionen für die Tests.

Alle Testdaten werden synthetisch in einer temporären Excel-Datei
erzeugt - es werden keine vertraulichen Originaldaten benötigt.
"""

from datetime import datetime, time

import pytest
from openpyxl import Workbook

from excel_import import MAX_COL

def zeile(**werte):
    """Baut eine Excel-Zeile mit MAX_COL Spalten. Ohne Angaben ergibt
    das eine gültige Standardveranstaltung; einzelne Spalten lassen
    sich über Schlüsselwörter überschreiben.
    """
    standard = {
        "titel": "Testveranstaltung",
        "id": 1000,
        "woche": 1,
        "gebuehr": "85,00 €",
        "datum_von": datetime(2026, 10, 5),
        "datum_bis": datetime(2026, 10, 9),
        "uhrzeit_von": time(9, 0),
        "uhrzeit_bis": time(16, 0),
        "ort": "Wiesbaden",
        "anzahl_tn": 20,
        "alter_von": 6,
        "alter_bis": 10,
        "fruehbetreuung": 1,
        "ferien": "Herbst",
        "kosten_vertrag": 100,
        "honorar_vor_nach": 0,
        "honorar_dauer": 100,
        "plz": 65189.0,
        "betreuungskosten": 0,
        "betreuung_stunden": 0,
        "betreuung_ferienprogramm": 0,
        "betreuung_extern": 0,
        "essen_kosten": 0,
        "essen_referenten": 0,
        "essen_gesamt": 0,
        "essen_preis": 0,
        "essen_zustaendigkeit": None,
    }
    standard.update(werte)

    spalten = [None] * MAX_COL
    spalten[1] = standard["titel"]
    spalten[2] = standard["id"]
    spalten[4] = standard["woche"]
    spalten[10] = standard["gebuehr"]
    spalten[11] = standard["datum_von"]
    spalten[12] = standard["datum_bis"]
    spalten[13] = standard["uhrzeit_von"]
    spalten[14] = standard["uhrzeit_bis"]
    spalten[15] = standard["ort"]
    spalten[16] = standard["anzahl_tn"]
    spalten[17] = standard["alter_von"]
    spalten[18] = standard["alter_bis"]
    spalten[19] = standard["fruehbetreuung"]
    spalten[23] = standard["kosten_vertrag"]
    spalten[27] = standard["honorar_vor_nach"]
    spalten[28] = standard["honorar_dauer"]
    spalten[32] = standard["betreuungskosten"]
    spalten[33] = standard["betreuung_stunden"]
    spalten[34] = standard["betreuung_ferienprogramm"]
    spalten[35] = standard["betreuung_extern"]
    spalten[36] = standard["essen_kosten"]
    spalten[37] = standard["essen_referenten"]
    spalten[38] = standard["essen_gesamt"]
    spalten[39] = standard["essen_preis"]
    spalten[40] = standard["essen_zustaendigkeit"]
    spalten[45] = standard["plz"]
    spalten[49] = standard["ferien"]
    return spalten


@pytest.fixture
def excel_datei(tmp_path):
    """Liefert eine Funktion, die aus Zeilen eine Excel-Datei mit dem
    Tabellenblatt "Übersicht" erzeugt und den Pfad zurückgibt.
    """

    def erstellen(zeilen):
        mappe = Workbook()
        blatt = mappe.active
        blatt.title = "Übersicht"
        blatt.append(["Überschrift"] * MAX_COL)  # Zeile 1 = Kopfzeile
        for eine_zeile in zeilen:
            blatt.append(eine_zeile)
        pfad = tmp_path / "test.xlsx"
        mappe.save(pfad)
        return pfad

    return erstellen