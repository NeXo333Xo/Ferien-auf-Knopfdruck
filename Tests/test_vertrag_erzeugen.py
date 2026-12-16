import unittest
from decimal import Decimal

from vertrag_erzeugen import (
    baue_vorlagenkontext,
    gruppiere_nach_id_woche_und_wer,
)
from models import Event, Kostenaufstellung, Referent


def erstelle_veranstaltung(
    source_row: int,
    event_id: str,
    week: int,
    wer: str | None,
    title: str | None = None,
    **felder,
) -> Event:
    veranstaltungsdaten = {
        "source_row": source_row,
        "event_id": event_id,
        "title": (
            title if title is not None else f"Testveranstaltung {source_row}"
        ),
        "week": week,
        "wer": wer,
        "kosten": Kostenaufstellung(),
        "referent": Referent(),
    }
    veranstaltungsdaten.update(felder)
    return Event(**veranstaltungsdaten)


class GruppierungNachIdWocheUndWerTests(unittest.TestCase):
    def test_gruppiert_nach_id_woche_und_wer_und_erhaelt_fehlendes_wer(self):
        veranstaltungen = [
            erstelle_veranstaltung(1, "9017", 1, "RM"),
            erstelle_veranstaltung(2, "9017", 1, "IZ"),
            erstelle_veranstaltung(3, "9017", 2, "RM"),
            erstelle_veranstaltung(4, "9017", 1, "RM"),
            erstelle_veranstaltung(5, "3006", 1, None),
        ]

        gruppiert = gruppiere_nach_id_woche_und_wer(veranstaltungen)

        self.assertEqual(len(gruppiert), 4)
        self.assertEqual(len(gruppiert[("9017", 1, "RM")]), 2)
        self.assertEqual(len(gruppiert[("9017", 1, "IZ")]), 1)
        self.assertEqual(len(gruppiert[("9017", 2, "RM")]), 1)
        self.assertEqual(len(gruppiert[("3006", 1, None)]), 1)
        self.assertEqual(
            sum(map(len, gruppiert.values())),
            len(veranstaltungen),
        )

    def test_vorlage_verwendet_den_veranstaltungstitel(self):
        veranstaltung = erstelle_veranstaltung(
            1,
            "9017",
            1,
            "RM",
            title="Echter Veranstaltungstitel",
        )

        kontext = baue_vorlagenkontext([veranstaltung])

        self.assertEqual(
            kontext["workshops"][0]["name"],
            "Echter Veranstaltungstitel / Woche 1",
        )

    def test_fehlende_angaben_erhalten_vorlagenvorgaenge_statt_none(self):
        kontext = baue_vorlagenkontext(
            [erstelle_veranstaltung(1, "9017", 1, "RM")]
        )

        self.assertEqual(
            kontext["veranstaltungsort"],
            "Nach Absprache zwischen VP1 und VP2",
        )
        self.assertEqual(kontext["mittagessen"], "Kein Mittagessen")
        self.assertEqual(
            kontext["betreuungspersonal"],
            "VP2 stellt zusätzlich Betreuungspersonal zur Verfügung.",
        )

    def test_kostenaufteilung_ordnet_alle_kostenarten_zu(self):
        veranstaltung = erstelle_veranstaltung(
            1,
            "9017",
            1,
            "RM",
            ferienzeitraum="herbst",
            kosten=Kostenaufstellung(
                kosten_vertrag=Decimal("150"),
                honorar_vor_und_nachbereitung=Decimal("20"),
                honorar_veranstaltungsdauer=Decimal("100"),
                material_brutto=Decimal("10"),
                raummiete=Decimal("5"),
                sonstiges=Decimal("15"),
            ),
        )

        kontext = baue_vorlagenkontext([veranstaltung])

        self.assertEqual(kontext["summe"], "150,00")
        self.assertEqual(kontext["kosten"]["herbst"]["honorar"], "120,00")
        self.assertEqual(kontext["kosten"]["herbst"]["material"], "10,00")
        self.assertEqual(kontext["kosten"]["herbst"]["raummiete"], "5,00")
        self.assertEqual(kontext["kosten"]["herbst"]["sonstiges"], "15,00")
        self.assertEqual(kontext["kosten"]["herbst"]["summe"], "150,00")
        self.assertEqual(kontext["kosten"]["ostern"]["summe"], "-")


if __name__ == "__main__":
    unittest.main()
