from datetime import date, time
from decimal import Decimal

from excel_import import load_events
from models import Event, Kostenaufstellung, Referent
from validation import pruefe_veranstaltung

from conftest import zeile

def event(**werte):
    """Gültiges Event, einzelne Felder überschreibbar."""
    standard = dict(
        source_row=2,
        event_id="1",
        title="Test",
        start_date=date(2026, 10, 5),
        end_date=date(2026, 10, 5),
        start_time=time(9, 0),
        end_time=time(12, 0),
        capacity=10,
        min_age=6,
        max_age=10,
        participant_fee=Decimal("10"),
        kosten=Kostenaufstellung(),
        referent=Referent(),
    )
    standard.update(werte)
    return Event(**standard)


def felder(probleme):
    return [p.feld for p in probleme]


def test_gueltiges_event_hat_keine_probleme():
    assert pruefe_veranstaltung(event()) == []


def test_ende_vor_beginn():
    probleme = pruefe_veranstaltung(event(end_date=date(2026, 10, 1)))

    assert felder(probleme) == ["Datum Ende"]
    assert probleme[0].zeile == 2


def test_endzeit_vor_startzeit_am_selben_tag():
    probleme = pruefe_veranstaltung(event(end_time=time(8, 0)))

    assert felder(probleme) == ["Uhrzeit bis"]


def test_endzeit_gleich_startzeit():
    probleme = pruefe_veranstaltung(event(end_time=time(9, 0)))

    assert felder(probleme) == ["Uhrzeit bis"]


def test_uebernachtung_darf_frueher_enden():
    probleme = pruefe_veranstaltung(
        event(end_date=date(2026, 10, 6), end_time=time(8, 0))
    )

    assert probleme == []


def test_alter_von_groesser_als_alter_bis():
    probleme = pruefe_veranstaltung(event(min_age=12, max_age=8))

    assert felder(probleme) == ["Alter von"]


def test_unplausible_altersgrenzen():
    probleme = pruefe_veranstaltung(event(min_age=-1, max_age=150))

    assert felder(probleme) == ["Alter von", "Alter bis"]


def test_negative_teilnehmerzahl_und_gebuehr():
    probleme = pruefe_veranstaltung(
        event(capacity=-3, participant_fee=Decimal("-5"))
    )

    assert felder(probleme) == ["Anzahl TN", "TN-Gebühr"]


def test_fehlende_optionale_werte_sind_unproblematisch():
    probleme = pruefe_veranstaltung(
        event(
            end_date=None, start_time=None, end_time=None,
            capacity=None, min_age=None, max_age=None,
            participant_fee=None,
        )
    )

    assert probleme == []


def test_validierung_im_import(excel_datei):
    pfad = excel_datei([
        zeile(alter_von=-1),
        zeile(anzahl_tn=-3),
        zeile(datum_bis=date(2026, 10, 1)),
    ])

    ergebnis = load_events(pfad)

    assert ergebnis.veranstaltungen == []
    assert {(p.zeile, p.feld) for p in ergebnis.fehler} == {
        (2, "Alter von"),
        (3, "Anzahl TN"),
        (4, "Datum Ende"),
    }