from datetime import datetime, date, time
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Callable

from openpyxl import load_workbook
from pydantic import ValidationError

from models import (
    Event,
    ImportProblem,
    ImportErgebnis,
    Kostenaufstellung,
    Referent,
)
from validation import pruefe_veranstaltung

# Gesamtzahl der ausgelesenen Spalten (A bis AX): deckt sowohl die
# Dashboard-/Open-Data-Felder (bis Spalte S) als auch die für die
# Vertragserstellung nötigen Kosten- und Referentenfelder ab.
MAX_COL = 50

# Spalten, deren Wert in Excel per Formel berechnet wird (Index ab 0).
# Mit data_only=True liest openpyxl nur den zuletzt von Excel
# gespeicherten Wert. Fehlt dieser, ist die Datei nie in Excel
# neu berechnet/gespeichert worden -> Warnung statt Absturz.
FORMEL_SPALTEN = {
    23: "Kosten (Vertrag)",
    27: "Honorar für Vor-und Nachbereitung",
    28: "Honorar für die Dauer der Veranstaltung",
}

# Monat des Veranstaltungsbeginns -> Ferien (hessische Schulferien).
FERIEN_NACH_MONAT = {
    3: "ostern",
    4: "ostern",
    6: "sommer",
    7: "sommer",
    8: "sommer",
    9: "sommer",
    10: "herbst",
}

# Fehlerwerte, die Excel in Zellen speichert, wenn eine Formel nicht
# berechnet werden kann. openpyxl liefert sie als Text zurück.
EXCEL_FEHLERWERTE = {
    "#VALUE!", "#DIV/0!", "#REF!", "#N/A", "#NAME?", "#NUM!", "#NULL!",
}


def parse_fee(value: str | int | float | None) -> Decimal | None:
    """Vereinheitlicht unterschiedliche Preisformate aus der Excel-Datei
    und konvertiert diese in Decimal. Leere Werte werden als None
    zurückgegeben. Ungültige Werte lösen einen ValueError aus.
    """
    if value is None:
        return None

    if isinstance(value, bool):
        raise ValueError(f"'{value}' ist kein gültiger Betrag.")

    if isinstance(value, str):
        value = value.replace("€", "").strip()

        if not value:
            return None

        if value.upper() in EXCEL_FEHLERWERTE:
            raise ValueError(
                f"Excel-Formel liefert den Fehlerwert '{value}'. "
                f"Ursache in dieser Zeile prüfen "
                f"(z. B. ungültiges Datum)."
            )

        if "," in value:
            value = value.replace(".", "").replace(",", ".")

    try:
        fee = Decimal(str(value))
    except InvalidOperation:
        raise ValueError(f"'{value}' ist kein gültiger Betrag.") from None

    # "NaN" und "Infinity" lassen sich als Decimal parsen, sind aber
    # keine brauchbaren Beträge.
    if not fee.is_finite():
        raise ValueError(f"'{value}' ist kein gültiger Betrag.")

    return fee


def parse_ganzzahl(value: str | int | float | None) -> int | None:
    """Wandelt Excel-Zahlen (int, float wie 29.0 oder Text wie "29")
    in int um. Leere Werte ergeben None, alles andere (z. B. 2.5 oder
    "abc") einen ValueError.
    """
    if value is None:
        return None

    if isinstance(value, bool):
        raise ValueError(f"'{value}' ist keine ganze Zahl.")

    if isinstance(value, int):
        return value

    if isinstance(value, float):
        if value.is_integer():
            return int(value)
        raise ValueError(f"'{value}' ist keine ganze Zahl.")

    if isinstance(value, str):
        text = value.strip()

        if not text:
            return None

        try:
            return int(text)
        except ValueError:
            raise ValueError(f"'{value}' ist keine ganze Zahl.") from None

    raise ValueError(f"'{value}' ist keine ganze Zahl.")


def parse_date(value: datetime | date | str | None) -> date | None:
    """Konvertiert datetime-Objekte in date-Objekte, indem der
    Uhrzeitanteil entfernt wird. Als Text eingegebene Daten
    (TT.MM.JJJJ oder JJJJ-MM-TT) werden ebenfalls akzeptiert.
    Alles andere löst einen ValueError aus.
    """
    if value is None:
        return None

    # datetime ist eine Unterklasse von date -> zuerst prüfen.
    if isinstance(value, datetime):
        return value.date()

    if isinstance(value, date):
        return value

    if isinstance(value, str):
        text = value.strip()

        if not text:
            return None

        for fmt in ("%d.%m.%Y", "%Y-%m-%d"):
            try:
                return datetime.strptime(text, fmt).date()
            except ValueError:
                pass

    raise ValueError(f"'{value}' ist kein gültiges Datum.")


def parse_uhrzeit(value: time | datetime | str | None) -> time | None:
    """Konvertiert Excel-Uhrzeiten in time-Objekte. Als Text
    eingegebene Zeiten (HH:MM oder HH:MM:SS) werden akzeptiert,
    alles andere löst einen ValueError aus.
    """
    if value is None:
        return None

    if isinstance(value, datetime):
        return value.time()

    if isinstance(value, time):
        return value

    if isinstance(value, str):
        text = value.strip()

        if not text:
            return None

        for fmt in ("%H:%M", "%H:%M:%S"):
            try:
                return datetime.strptime(text, fmt).time()
            except ValueError:
                pass

    raise ValueError(f"'{value}' ist keine gültige Uhrzeit.")

def parse_ja_nein(value: bool | int | float | str | None) -> bool | None:
    """Interpretiert Ja/Nein- und 0/1-Werte aus Excel als bool."""
    if value is None:
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)) and value in (0, 1):
        return bool(value)

    normalized = str(value).strip().lower()

    if normalized in {"ja", "1", "true"}:
        return True
    if normalized in {"nein", "0", "false"}:
        return False

    return None


def parse_ferienzeitraum(value: str | int | float | None) -> str | None:
    """Liest die manuell gepflegte Ferienkategorie aus Excel ein."""
    if value is None:
        return None

    normalized = str(value).strip().lower()
    if not normalized:
        return None
    if normalized not in {"ostern", "sommer", "herbst", "workshop"}:
        raise ValueError(
            "Ferien muss Ostern, Sommer, Herbst oder Workshop sein."
        )
    return normalized


def ferienzeitraum_aus_datum(start_date: date | None) -> str | None:
    """Leitet die Ferien aus dem Monat des Veranstaltungsbeginns ab.

    Grundlage sind die hessischen Schulferien. Andere Monate (z. B.
    Winterferien) ergeben None, weil der Vertrag dafür keine eindeutige
    Zeile in der Kostenaufstellung hat.
    """
    if start_date is None:
        return None
    return FERIEN_NACH_MONAT.get(start_date.month)


def as_text(value: str | int | float | None) -> str | None:
    """Erzwingt Text für Felder, die inhaltlich Text sind (PLZ,
    Telefonnummer), von Excel aber als Zahl gespeichert wurden.

    Ohne diese Umwandlung lehnt Pydantic den Zahlentyp für ein
    str-Feld ab (dataclass hätte das kommentarlos durchgelassen) -
    und bei direkter str()-Umwandlung eines float würde "55494.0"
    statt "55494" rauskommen bzw. eine führende Null verloren gehen,
    falls die PLZ mit 0 beginnt. Leere Texte werden zu None.
    """
    if value is None:
        return None

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    text = str(value).strip()

    return text or None


def _konvertieren(
    parser: Callable,
    value,
    row_number: int,
    feld: str,
    probleme: list[ImportProblem],
):
    """Wendet einen Parser an. Bei einem ungültigen Wert wird ein
    Fehler mit Zeilennummer und Spaltenname vermerkt und None
    zurückgegeben, statt das Programm abstürzen zu lassen.
    """
    try:
        return parser(value)
    except ValueError as exc:
        probleme.append(
            ImportProblem(zeile=row_number, feld=feld, meldung=str(exc))
        )
        return None


def _zeile_einlesen(
    row_number: int, row: tuple, probleme: list[ImportProblem]
) -> Event | None:
    """Wandelt eine Excel-Zeile in ein Event um. Alle gefundenen
    Probleme landen in ``probleme``. Gibt None zurück, wenn kein Event
    gebaut werden kann.
    """
    title = as_text(row[1])
    event_id = as_text(row[2])

    # Pflichtfelder: ohne Bezeichnung oder ID ist kein Event möglich.
    if title is None:
        probleme.append(
            ImportProblem(
                zeile=row_number,
                feld="Verwendungszweck",
                meldung="Pflichtfeld fehlt (Veranstaltungsbezeichnung).",
            )
        )
    if event_id is None:
        probleme.append(
            ImportProblem(
                zeile=row_number,
                feld="ID-Nr.",
                meldung="Pflichtfeld fehlt (Veranstaltungs-ID).",
            )
        )
    if title is None or event_id is None:
        return None

    def konvertiere(parser, index: int, feld: str):
        return _konvertieren(parser, row[index], row_number, feld, probleme)

    # Fehlende gespeicherte Formelwerte: Warnung, kein Abbruch.
    for index, feld in FORMEL_SPALTEN.items():
        if row[index] is None:
            probleme.append(
                ImportProblem(
                    zeile=row_number,
                    feld=feld,
                    meldung=(
                        "Kein gespeicherter Formelwert vorhanden. "
                        "Excel-Datei in Excel öffnen und speichern."
                    ),
                    stufe="Warnung",
                )
            )

    kosten = Kostenaufstellung(
        kosten_vertrag=konvertiere(parse_fee, 23, "Kosten (Vertrag)"),
        honorar_pro_stunde=konvertiere(parse_fee, 24, "Honorar/Stunde"),
        honorar_pro_tag=konvertiere(parse_fee, 25, "Honorar/Tag"),
        vor_und_nachbereitung=parse_ja_nein(row[26]),
        honorar_vor_und_nachbereitung=konvertiere(
            parse_fee, 27, "Honorar für Vor-und Nachbereitung"
        ),
        honorar_veranstaltungsdauer=konvertiere(
            parse_fee, 28, "Honorar für die Dauer der Veranstaltung"
        ),
        material_brutto=konvertiere(parse_fee, 29, "Material brutto"),
        sonstiges=konvertiere(parse_fee, 30, "Sonstiges"),
        raummiete=konvertiere(parse_fee, 31, "Raummiete"),
        betreuungskosten=konvertiere(parse_fee, 32, "BETREUER Kosten"),
        betreuung_stunden_taeglich=konvertiere(
            parse_fee, 33, "BETREUER Stunden täglich"
        ),
        betreuung_ferienprogramm=konvertiere(
            parse_ganzzahl, 34, "BETREUER Ferienprogramm"
        ),
        betreuung_extern=konvertiere(
            parse_ganzzahl, 35, "BETREUER Extern"
        ),
        essen_kosten=konvertiere(parse_fee, 36, "ESSEN Kosten"),
        essen_anzahl_referenten=konvertiere(
            parse_ganzzahl, 37, "ESSEN Anzahl Referenten"
        ),
        essen_anzahl_gesamt=konvertiere(
            parse_ganzzahl, 38, "Anzahl Essen insgesamt"
        ),
        essen_preis_pro_essen=konvertiere(
            parse_fee, 39, "ESSEN Preis pro Essen"
        ),
        essen_zustaendigkeit=as_text(row[40]),
    )

    referent = Referent(
        institution=as_text(row[41]),
        nachname=as_text(row[42]),
        vorname=as_text(row[43]),
        strasse=as_text(row[44]),
        plz=as_text(row[45]),
        wohnort=as_text(row[46]),
        telefon=as_text(row[47]),
        email=as_text(row[48]),
    )

    start_date = konvertiere(parse_date, 11, "Datum Anfang")

    # Pflichtfeld Veranstaltungsbeginn. Wurde der Wert schon als
    # ungültig gemeldet, nicht noch einmal als "fehlend" melden.
    if start_date is None and row[11] is None:
        probleme.append(
            ImportProblem(
                zeile=row_number,
                feld="Datum Anfang",
                meldung="Pflichtfeld fehlt (Veranstaltungsbeginn).",
            )
        )

    try:
        return Event(
            source_row=row_number,
            event_id=event_id,
            title=title,
            wer=as_text(row[3]),
            week=konvertiere(parse_ganzzahl, 4, "WOCHE"),
            # Eine Angabe in der Excel-Datei hat Vorrang vor der Ableitung.
            ferienzeitraum=(
                konvertiere(parse_ferienzeitraum, 49, "Ferien")
                or ferienzeitraum_aus_datum(start_date)
            ),
            status_vertrag=as_text(row[5]),
            start_date=start_date,
            end_date=konvertiere(parse_date, 12, "Datum Ende"),
            start_time=konvertiere(parse_uhrzeit, 13, "Uhrzeit von"),
            end_time=konvertiere(parse_uhrzeit, 14, "Uhrzeit bis"),
            location=as_text(row[15]),
            early_care=konvertiere(parse_ja_nein, 19, "FB"),
            capacity=konvertiere(parse_ganzzahl, 16, "Anzahl TN"),
            min_age=konvertiere(parse_ganzzahl, 17, "Alter von"),
            max_age=konvertiere(parse_ganzzahl, 18, "Alter bis"),
            participant_fee=konvertiere(parse_fee, 10, "TN-Gebühr"),
            kosten=kosten,
            referent=referent,
        )
    except ValidationError as exc:
        # Sicherheitsnetz: Pydantic-Fehler, die oben nicht abgefangen
        # wurden, werden als verständliche Meldung ausgegeben.
        for err in exc.errors():
            probleme.append(
                ImportProblem(
                    zeile=row_number,
                    feld=".".join(str(p) for p in err["loc"]),
                    meldung=err["msg"],
                )
            )
        return None

def load_events(file_path: str | Path) -> ImportErgebnis:
    """Liest die Veranstaltungsdaten aus dem Tabellenblatt „Übersicht“
    der angegebenen Excel-Datei ein und überführt diese in ein
    ImportErgebnis (fehlerfreie Events + alle gefundenen Probleme).

    Leere Veranstaltungszeilen werden übersprungen und mehrfach
    vorkommende Veranstaltungs-IDs bleiben erhalten. Zeilen mit
    Fehlern werden nicht übernommen, sondern mit Excel-Zeilennummer
    in ``probleme`` gemeldet; der Import bricht dabei nicht ab.
    Die ursprüngliche Excel-Datei wird nicht verändert.
    """
    workbook = load_workbook(
        file_path,
        read_only=True,
        data_only=True
    )

    ergebnis = ImportErgebnis()

    try:
        sheet = workbook["Übersicht"]

        rows = sheet.iter_rows(
            min_row=2,
            max_col=MAX_COL,
            values_only=True
        )

        for row_number, row in enumerate(rows, start=2):
            # read_only-Zeilen können kürzer als MAX_COL sein.
            row = tuple(row) + (None,) * (MAX_COL - len(row))

            # Zeilen ohne Veranstaltungsbezeichnung und ID überspringen.
            if as_text(row[1]) is None and as_text(row[2]) is None:
                continue

            zeilen_probleme: list[ImportProblem] = []
            event = _zeile_einlesen(row_number, row, zeilen_probleme)

            if event is not None:
                zeilen_probleme.extend(pruefe_veranstaltung(event))
                kostenaufteilung = (
                    event.kosten.honorar_vor_und_nachbereitung,
                    event.kosten.honorar_veranstaltungsdauer,
                    event.kosten.material_brutto,
                    event.kosten.raummiete,
                    event.kosten.sonstiges,
                )
                if (
                    event.ferienzeitraum is None
                    and any(
                        betrag is not None and betrag != 0
                        for betrag in kostenaufteilung
                    )
                ):
                    zeilen_probleme.append(
                        ImportProblem(
                            zeile=row_number,
                            feld="Ferien",
                            meldung=(
                                "Ferien fehlt und lässt sich nicht aus dem "
                                "Datum ableiten. Die Einzelkosten können daher "
                                "keiner Ferienzeile im Vertrag zugeordnet werden."
                            ),
                            stufe="Warnung",
                        )
                    )

            ergebnis.probleme.extend(zeilen_probleme)

            hat_fehler = any(i.stufe == "Fehler" for i in zeilen_probleme)
            if event is not None and not hat_fehler:
                ergebnis.veranstaltungen.append(event)

    finally:
        workbook.close()

    return ergebnis