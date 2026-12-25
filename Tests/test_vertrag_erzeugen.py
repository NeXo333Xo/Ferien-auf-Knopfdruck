import unittest
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from docx import Document

from vertrag_erzeugen import (
    baue_vorlagenkontext,
    erzeuge_vertraege,
    gruppiere_nach_referent,
    gruppiere_nach_id_woche_und_wer,
    pruefe_vertragspartner,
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

    def test_jahresvertrag_gruppiert_nach_referent_ueber_ids(self):
        anna = Referent(nachname="Muster", vorname="Anna")
        veranstaltungen = [
            erstelle_veranstaltung(1, "9017", 1, "RM", referent=anna),
            erstelle_veranstaltung(
                2,
                "3006",
                2,
                "IZ",
                referent=Referent(nachname=" muster", vorname="ANNA "),
            ),
            erstelle_veranstaltung(
                3,
                "9017",
                1,
                "RM",
                referent=Referent(nachname="Muster", vorname="Ben"),
            ),
        ]

        gruppen = gruppiere_nach_referent(veranstaltungen).values()

        self.assertEqual(
            [[v.source_row for v in gruppe] for gruppe in gruppen],
            [[1, 2], [3]],
        )

    def test_ohne_namen_wird_nach_id_und_wer_getrennt(self):
        veranstaltungen = [
            erstelle_veranstaltung(1, "9017", 1, "RM"),
            erstelle_veranstaltung(2, "9017", 2, "RM"),
            erstelle_veranstaltung(3, "3006", 1, None),
        ]

        gruppen = gruppiere_nach_referent(veranstaltungen).values()

        self.assertEqual([len(gruppe) for gruppe in gruppen], [2, 1])

    def test_abweichende_kontaktdaten_melden_warnung(self):
        veranstaltungen = [
            erstelle_veranstaltung(
                zeile,
                "9017",
                1,
                "RM",
                referent=Referent(nachname="Muster", email=email),
            )
            for zeile, email in ((2, "a@test.de"), (3, "a@test.de"), (4, "b@test.de"))
        ]

        probleme = pruefe_vertragspartner(veranstaltungen)

        self.assertEqual([p.zeile for p in probleme], [4])
        self.assertEqual(probleme[0].stufe, "Warnung")
        self.assertIn("email", probleme[0].meldung)

    def test_vertragspartner_ist_name_mit_institution_als_ersatz(self):
        for referent, erwartet in (
            (
                Referent(nachname="Muster", vorname="Anna", institution="Verein"),
                "Anna Muster",
            ),
            (Referent(institution="Verein"), "Verein"),
        ):
            kontext = baue_vorlagenkontext(
                [erstelle_veranstaltung(1, "1", 1, None, referent=referent)]
            )
            self.assertEqual(kontext["vertragspartner"], erwartet)

    def test_vertrag_enthaelt_alle_workshops_und_ueberschreibt_nichts(self):
        veranstaltungen = [
            erstelle_veranstaltung(
                zeile,
                event_id,
                1,
                None,
                title=titel,
                referent=Referent(nachname=nachname, vorname="Anna"),
            )
            for zeile, event_id, titel, nachname in (
                (1, "1", "Workshop A", "Müller"),
                (2, "2", "Workshop B", "Müller"),
                (3, "3", "Workshop C", "Möller"),
                (4, "4", "Workshop D", "Mu/ster"),
                (5, "5", "Workshop E", "Mu?ster"),
            )
        ]
        vorlagenpfad = (
            Path(__file__).resolve().parents[1]
            / "vertrag_vorlagen"
            / "word_vorlage_2.docx"
        )

        with TemporaryDirectory() as ordner:
            dateien = erzeuge_vertraege(veranstaltungen, vorlagenpfad, ordner)

            self.assertEqual(
                [datei.name for datei in dateien],
                [
                    "Vertrag_Müller_Anna_2026.docx",
                    "Vertrag_Möller_Anna_2026.docx",
                    "Vertrag_Mu_ster_Anna_2026.docx",
                    "Vertrag_Mu_ster_Anna_2026_2.docx",
                ],
            )
            tabellen = Document(dateien[0]).tables
            text = "\n".join(
                zelle.text
                for tabelle in tabellen
                for zeile in tabelle.rows
                for zelle in zeile.cells
            )

        self.assertIn("Workshop A", text)
        self.assertIn("Workshop B", text)
        partnerzeilen = {
            zeile.cells[0].text.strip(): zeile.cells[1].text
            for zeile in tabellen[0].rows
        }
        self.assertEqual(partnerzeilen["Vertragspartner*in"], "Anna Müller")

    def test_erzeugt_einen_vertrag_fuer_mehrere_wochen(self):
        veranstaltungen = [
            erstelle_veranstaltung(
                1,
                "9017",
                1,
                "RM",
                title="Erstes Angebot",
            ),
            erstelle_veranstaltung(
                2,
                "9017",
                2,
                "RM",
                title="Zweites Angebot",
            ),
        ]
        vorlagenpfad = (
            Path(__file__).resolve().parents[1]
            / "vertrag_vorlagen"
            / "word_vorlage_2.docx"
        )

        with TemporaryDirectory() as temporaerer_ordner:
            dateien = erzeuge_vertraege(
                veranstaltungen,
                vorlagenpfad,
                temporaerer_ordner,
            )

            self.assertEqual(len(dateien), 1)
            self.assertEqual(
                dateien[0].name,
                "Vertrag_ID_9017_Wer_RM_2026.docx",
            )
            with ZipFile(dateien[0]) as dokument:
                self.assertIsNone(dokument.testzip())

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

    def test_ferien_und_woche_stehen_vor_dem_titel(self):
        for woche, erwartet in ((1, "Ostern 1 / Töpfern"), (None, "Ostern / Töpfern")):
            kontext = baue_vorlagenkontext(
                [
                    erstelle_veranstaltung(
                        1,
                        "1",
                        woche,
                        None,
                        title="Töpfern",
                        ferienzeitraum="ostern",
                    )
                ]
            )
            self.assertEqual(kontext["workshops"][0]["name"], erwartet)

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
