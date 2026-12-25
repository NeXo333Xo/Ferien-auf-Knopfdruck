from datetime import date, datetime, time
from decimal import Decimal

import pytest

from conftest import zeile
from excel_import import (
    as_text,
    load_events,
    parse_date,
    parse_ferienzeitraum,
    parse_fee,
    parse_ganzzahl,
    parse_ja_nein,
    parse_uhrzeit,
)

# --- Erfolgreicher Import ---------------------------------------------

def test_erfolgreicher_import(excel_datei):
    pfad = excel_datei([zeile(id=1000), zeile(id=1001, titel="Zweite")])

    ergebnis = load_events(pfad)

    assert ergebnis.probleme == []
    assert len(ergebnis.veranstaltungen) == 2

    erste = ergebnis.veranstaltungen[0]
    assert erste.source_row == 2
    assert erste.event_id == "1000"
    assert erste.title == "Testveranstaltung"
    assert erste.start_date == date(2026, 10, 5)
    assert erste.end_date == date(2026, 10, 9)
    assert erste.start_time == time(9, 0)
    assert erste.capacity == 20
    assert erste.early_care is True
    assert erste.participant_fee == Decimal("85.00")
    assert erste.kosten.kosten_vertrag == Decimal("100")
    # PLZ kommt als float aus Excel und muss als Text ankommen.
    assert erste.referent.plz == "65189"

    assert ergebnis.veranstaltungen[1].source_row == 3


# --- Preisformate -----------------------------------------------------

@pytest.mark.parametrize(
    "eingabe, erwartet",
    [
        ("85,00 €", Decimal("85.00")),
        ("€17,00 ", Decimal("17.00")),
        ("1.234,50 €", Decimal("1234.50")),
        ("17", Decimal("17")),
        ("0", Decimal("0")),
        (12.5, Decimal("12.5")),
        (0, Decimal("0")),
        (1504, Decimal("1504")),
        ("", None),
        ("   ", None),
        ("€", None),
        (None, None),
    ],
)
def test_preisformate(eingabe, erwartet):
    assert parse_fee(eingabe) == erwartet


@pytest.mark.parametrize(
    "eingabe", ["abc", "NaN", "Infinity", "#VALUE!", "#div/0!", True]
)
def test_ungueltige_preise(eingabe):
    with pytest.raises(ValueError):
        parse_fee(eingabe)


def test_excel_fehlerwert_meldung_nennt_formel():
    with pytest.raises(ValueError, match="Excel-Formel"):
        parse_fee("#VALUE!")


# --- Leere Zeilen -----------------------------------------------------

def test_leere_zeilen_werden_uebersprungen(excel_datei):
    leer = [None] * 49
    nur_leerzeichen = zeile(titel="  ", id="  ")
    pfad = excel_datei([zeile(id=1), leer, nur_leerzeichen, zeile(id=2)])

    ergebnis = load_events(pfad)

    assert [e.event_id for e in ergebnis.veranstaltungen] == ["1", "2"]
    assert ergebnis.probleme == []
    # Zeilennummern bleiben die der Excel-Datei.
    assert [e.source_row for e in ergebnis.veranstaltungen] == [2, 5]


# --- Doppelte IDs -----------------------------------------------------

def test_doppelte_ids_bleiben_erhalten(excel_datei):
    pfad = excel_datei([zeile(id=1000), zeile(id=1000, titel="Nochmal")])

    ergebnis = load_events(pfad)

    assert len(ergebnis.veranstaltungen) == 2
    assert [e.event_id for e in ergebnis.veranstaltungen] == ["1000", "1000"]
    assert ergebnis.fehler == []


# --- Fehlende und ungültige Werte -------------------------------------

def test_fehlende_optionale_werte_fuehren_nicht_zum_absturz(excel_datei):
    pfad = excel_datei([
        zeile(
            gebuehr=None, uhrzeit_von=None, uhrzeit_bis=None,
            datum_bis=None, ort=None, anzahl_tn=None,
            alter_von=None, alter_bis=None, woche=None, plz=None,
        )
    ])

    ergebnis = load_events(pfad)

    assert ergebnis.fehler == []
    event = ergebnis.veranstaltungen[0]
    assert event.participant_fee is None
    assert event.capacity is None
    assert event.end_date is None
    assert event.referent.plz is None


def test_fehlende_bezeichnung(excel_datei):
    pfad = excel_datei([zeile(), zeile(titel=None, id=7)])

    ergebnis = load_events(pfad)

    assert len(ergebnis.veranstaltungen) == 1
    assert len(ergebnis.fehler) == 1
    assert ergebnis.fehler[0].zeile == 3
    assert ergebnis.fehler[0].feld == "Verwendungszweck"


def test_fehlende_id(excel_datei):
    ergebnis = load_events(excel_datei([zeile(id=None)]))

    assert ergebnis.veranstaltungen == []
    assert ergebnis.fehler[0].feld == "ID-Nr."


def test_fehlendes_startdatum(excel_datei):
    ergebnis = load_events(excel_datei([zeile(datum_von=None)]))

    assert ergebnis.veranstaltungen == []
    assert ergebnis.fehler[0].feld == "Datum Anfang"
    assert "Pflichtfeld" in ergebnis.fehler[0].meldung


def test_ungueltige_werte_werden_mit_zeilennummer_gemeldet(excel_datei):
    pfad = excel_datei([
        zeile(),
        zeile(gebuehr="abc"),
        zeile(datum_von="31.13.2026"),
        zeile(anzahl_tn="viele"),
        zeile(uhrzeit_von="später"),
    ])

    ergebnis = load_events(pfad)

    assert len(ergebnis.veranstaltungen) == 1
    gemeldet = {(p.zeile, p.feld) for p in ergebnis.fehler}
    assert gemeldet == {
        (3, "TN-Gebühr"),
        (4, "Datum Anfang"),
        (5, "Anzahl TN"),
        (6, "Uhrzeit von"),
    }


def test_fehlerhafte_zeile_bricht_import_nicht_ab(excel_datei):
    pfad = excel_datei([zeile(id=1), zeile(gebuehr="abc"), zeile(id=3)])

    ergebnis = load_events(pfad)

    assert [e.event_id for e in ergebnis.veranstaltungen] == ["1", "3"]


def test_excel_fehlerwert_in_formelspalte(excel_datei):
    ergebnis = load_events(excel_datei([zeile(kosten_vertrag="#VALUE!")]))

    assert ergebnis.veranstaltungen == []
    assert ergebnis.fehler[0].feld == "Kosten (Vertrag)"
    assert "#VALUE!" in ergebnis.fehler[0].meldung


def test_fehlender_formelwert_ist_nur_eine_warnung(excel_datei):
    ergebnis = load_events(excel_datei([zeile(kosten_vertrag=None)]))

    assert len(ergebnis.veranstaltungen) == 1
    assert ergebnis.fehler == []
    assert [w.feld for w in ergebnis.warnungen] == ["Kosten (Vertrag)"]



# --- Einzelne Parser --------------------------------------------------

def test_parse_ganzzahl():
    assert parse_ganzzahl(29) == 29
    assert parse_ganzzahl(29.0) == 29
    assert parse_ganzzahl(" 29 ") == 29
    assert parse_ganzzahl("") is None
    assert parse_ganzzahl(None) is None
    for falsch in (2.5, "abc", True):
        with pytest.raises(ValueError):
            parse_ganzzahl(falsch)


def test_parse_date():
    assert parse_date(date(2026, 10, 5)) == date(2026, 10, 5)
    assert parse_date("05.10.2026") == date(2026, 10, 5)
    assert parse_date("2026-10-05") == date(2026, 10, 5)
    assert parse_date(None) is None
    for falsch in ("31.13.2026", "text", 45000):
        with pytest.raises(ValueError):
            parse_date(falsch)


def test_parse_uhrzeit():
    assert parse_uhrzeit(time(9, 0)) == time(9, 0)
    assert parse_uhrzeit("9:30") == time(9, 30)
    assert parse_uhrzeit(None) is None
    with pytest.raises(ValueError):
        parse_uhrzeit("25:99")


def test_parse_ja_nein():
    assert parse_ja_nein("Ja") is True
    assert parse_ja_nein(" nein ") is False
    assert parse_ja_nein(1) is True
    assert parse_ja_nein(0) is False
    assert parse_ja_nein(None) is None
    assert parse_ja_nein("vielleicht") is None


def test_importiert_ferienzeitraum_und_zusatzkosten(excel_datei):
    ergebnis = load_events(
        excel_datei(
            [
                zeile(
                    ferien="Herbst",
                    betreuungskosten=25,
                    betreuung_stunden=5.5,
                    betreuung_ferienprogramm=2,
                    betreuung_extern=1,
                    essen_kosten=40,
                    essen_referenten=1,
                    essen_gesamt=10,
                    essen_preis="4,00",
                    essen_zustaendigkeit="Catering",
                )
            ]
        )
    )

    event = ergebnis.veranstaltungen[0]
    assert event.ferienzeitraum == "herbst"
    assert event.kosten.betreuungskosten == Decimal("25")
    assert event.kosten.betreuung_stunden_taeglich == Decimal("5.5")
    assert event.kosten.betreuung_ferienprogramm == 2
    assert event.kosten.betreuung_extern == 1
    assert event.kosten.essen_kosten == Decimal("40")
    assert event.kosten.essen_anzahl_referenten == 1
    assert event.kosten.essen_anzahl_gesamt == 10
    assert event.kosten.essen_preis_pro_essen == Decimal("4.00")
    assert event.kosten.essen_zustaendigkeit == "Catering"


def test_fehlender_ferienzeitraum_meldet_warnung_ohne_event_zu_verwerfen(
    excel_datei,
):
    ergebnis = load_events(
        excel_datei(
            [
                zeile(
                    ferien=None,
                    datum_von=datetime(2026, 1, 5),
                    datum_bis=datetime(2026, 1, 9),
                )
            ]
        )
    )

    assert len(ergebnis.veranstaltungen) == 1
    assert any(
        problem.feld == "Ferien" and problem.stufe == "Warnung"
        for problem in ergebnis.probleme
    )


@pytest.mark.parametrize(
    ("beginn", "angabe", "erwartet"),
    [
        (datetime(2026, 3, 30), None, "ostern"),
        (datetime(2026, 6, 29), None, "sommer"),
        (datetime(2026, 10, 5), None, "herbst"),
        (datetime(2026, 12, 28), None, None),
        (datetime(2026, 10, 5), "Workshop", "workshop"),
    ],
)
def test_ferienzeitraum_wird_aus_datum_abgeleitet(
    excel_datei, beginn, angabe, erwartet
):
    ergebnis = load_events(
        excel_datei(
            [zeile(ferien=angabe, datum_von=beginn, datum_bis=beginn)]
        )
    )

    assert ergebnis.veranstaltungen[0].ferienzeitraum == erwartet


def test_parse_ferienzeitraum():
    assert parse_ferienzeitraum(" Herbst ") == "herbst"
    assert parse_ferienzeitraum(None) is None
    with pytest.raises(ValueError):
        parse_ferienzeitraum("Winter")


def test_as_text():
    assert as_text(55494.0) == "55494"
    assert as_text(" Wiesbaden ") == "Wiesbaden"
    assert as_text("   ") is None
    assert as_text(None) is None