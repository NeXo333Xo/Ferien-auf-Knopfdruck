from datetime import datetime, date
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook
from models import Event, Kostenaufstellung, Referent

# Gesamtzahl der ausgelesenen Spalten (A bis AW): deckt sowohl die
# Dashboard-/Open-Data-Felder (bis Spalte S) als auch die für die
# Vertragserstellung nötigen Kosten- und Referentenfelder ab.
MAX_COL = 49


def parse_fee(value: str | int | float | None) -> Decimal | None:
    """Vereinheitlicht unterschiedliche Preisformate aus der Excel-Datei
    und konvertiert diese in Decimal. Leere Werte werden als None
    zurückgegeben.
    """
    if value is None:
        return None

    if isinstance(value, str):
        value = value.replace("€", "").strip()

        if not value:
            return None

        if "," in value:
            value = value.replace(".", "").replace(",", ".")

    return Decimal(str(value))


def parse_date(value: datetime | date | None) -> date | None:
    """Konvertiert datetime-Objekte in date-Objekte, indem der
    Uhrzeitanteil entfernt wird. Bereits vorhandene Datumswerte
    und None bleiben unverändert.
    """
    if isinstance(value, datetime):
        return value.date()

    return value


def parse_ja_nein(value: str | None) -> bool | None:
    """Interpretiert die Excel-Spalte "Vor- und Nachbereitung?" (Werte
    "Ja" / "Nein" / leer) als bool. Unbekannte oder leere Werte werden
    als None zurückgegeben, statt stillschweigend als False gewertet
    zu werden.
    """
    if value is None:
        return None

    normalized = str(value).strip().lower()

    if normalized == "ja":
        return True
    if normalized == "nein":
        return False

    return None


def as_text(value: str | int | float | None) -> str | None:
    """Erzwingt Text für Felder, die inhaltlich Text sind (PLZ,
    Telefonnummer), von Excel aber als Zahl gespeichert wurden.

    Ohne diese Umwandlung lehnt Pydantic den Zahlentyp für ein
    str-Feld ab (dataclass hätte das kommentarlos durchgelassen) -
    und bei direkter str()-Umwandlung eines float würde "55494.0"
    statt "55494" rauskommen bzw. eine führende Null verloren gehen,
    falls die PLZ mit 0 beginnt.
    """
    if value is None:
        return None

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value).strip()


def load_events(file_path: str | Path) -> list[Event]:
    """Liest die Veranstaltungsdaten aus dem Tabellenblatt „Übersicht“
    der angegebenen Excel-Datei ein und überführt diese in eine
    Liste von Event-Objekten.

    Leere Veranstaltungszeilen werden übersprungen und mehrfach
    vorkommende Veranstaltungs-IDs bleiben erhalten.
    Die ursprüngliche Excel-Datei wird nicht verändert.
    """
    workbook = load_workbook(
        file_path,
        read_only=True,
        data_only=True
    )

    events: list[Event] = []

    try:
        sheet = workbook["Übersicht"]

        rows = sheet.iter_rows(
            min_row=2,
            max_col=MAX_COL,
            values_only=True
        )

        # Zeilen ohne Veranstaltungsbezeichnung und ID überspringen.
        for row_number, row in enumerate(rows, start=2):
            title = row[1]
            event_id = row[2]

            if(
                not str(title or "").strip()
                and not str(
                    event_id if event_id is not None else ""
                ).strip()
            ):
                continue

            # Vorhandensein der erforderlichen Pflichtfelder prüfen.
            if(
                title is None
                or not str(title).strip()
                or event_id is None
                or not str(event_id).strip()
            ):
                raise ValueError(
                    f"Fehlende Veranstaltungsbezeichnung "
                    f"oder ID in Zeile {row_number}"
                )

            kosten = Kostenaufstellung(
                kosten_vertrag=parse_fee(row[23]),
                honorar_pro_stunde=parse_fee(row[24]),
                honorar_pro_tag=parse_fee(row[25]),
                vor_und_nachbereitung=parse_ja_nein(row[26]),
                honorar_vor_und_nachbereitung=parse_fee(row[27]),
                honorar_veranstaltungsdauer=parse_fee(row[28]),
                material_brutto=parse_fee(row[29]),
                sonstiges=parse_fee(row[30]),
                raummiete=parse_fee(row[31]),
            )

            referent = Referent(
                institution=row[41],
                nachname=row[42],
                vorname=row[43],
                strasse=row[44],
                plz=as_text(row[45]),
                wohnort=row[46],
                telefon=as_text(row[47]),
                email=row[48],
            )

            event = Event(
                source_row=row_number,
                event_id=str(event_id).strip(),
                title=str(title).strip(),
                wer=row[3],
                week=row[4],
                status_vertrag=row[5],
                start_date=parse_date(row[11]),
                end_date=parse_date(row[12]),
                start_time=row[13],
                end_time=row[14],
                location=row[15],
                capacity=row[16],
                min_age=row[17],
                max_age=row[18],
                participant_fee=parse_fee(row[10]),
                kosten=kosten,
                referent=referent,
            )

            events.append(event)

    finally:
        workbook.close()

    return events
