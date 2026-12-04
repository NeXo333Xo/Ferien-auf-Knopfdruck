from datetime import datetime, date
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook
from models import Event

"""
Vereinheitlicht unterschiedliche Preisformate aus der Excel-Datei
und konvertiert diese in Decimal. Leere Werte werden als None
zurückgegeben.
"""
def parse_fee(value: str | int | float | None) -> Decimal | None:
    if value is None:
        return None
    
    if isinstance(value, str):
        value = value.replace("€", "").strip()

        if not value:
            return None
        
        if "," in value:
            value = value.replace(".", "").replace(",", ".")

    return Decimal(str(value))

"""
Konvertiert datetime-Objekte in date-Objekte, indem der
Uhrzeitanteil entfernt wird. Bereits vorhandene Datumswerte
und None bleiben unverändert.
"""
def parse_date(value: datetime | date | None) -> date | None:
    if isinstance(value, datetime):
        return value.date()

    return value

"""
Liest die Veranstaltungsdaten aus dem Tabellenblatt „Übersicht“
der angegebenen Excel-Datei ein und überführt diese in eine
Liste von Event-Objekten.

Leere Veranstaltungszeilen werden übersprungen und mehrfach
vorkommende Veranstaltungs-IDs bleiben erhalten.
Die ursprüngliche Excel-Datei wird nicht verändert.
"""
def load_events(file_path: str | Path) -> list[Event]:
    workbook = load_workbook(
        file_path,
        read_only=True,
        data_only=True
    )

    events: list[Event] = []

    try:
        sheet = workbook["Übersicht"]

        # Kopfzeile überspringen und die Spalten A bis S auslesen.
        rows = sheet.iter_rows(
            min_row=2,
            max_col=19,
            values_only=True
        )

        for row_number, row in enumerate(rows, start=2):
            title = row[1]
            event_id = row[2]

            # Zeilen ohne Veranstaltungsbezeichnung und ID überspringen.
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

            # Excel-Zellwerte den Attributen des Event-Modells zuordnen.
            event = Event(
                source_row=row_number,
                event_id=str(event_id).strip(),
                title=str(title).strip(),
                week=row[4],
                start_date=parse_date(row[11]),
                end_date=parse_date(row[12]),
                start_time=row[13],
                end_time=row[14],
                location=row[15],
                capacity=row[16],
                min_age=row[17],
                max_age=row[18],
                participant_fee=parse_fee(row[10])
            )

            events.append(event)

    finally:
        # Excel-Datei auch im Fehlerfall zuverlässig schließen.
        workbook.close()

    return events
            