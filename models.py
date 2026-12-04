from dataclasses import dataclass
from datetime import date, time
from decimal import Decimal

"""
Repräsentiert eine einzelne Veranstaltung des Ferienprogramms.

Dient als gemeinsames Datenmodell für den Excel-Import,
das Dashboard, die Vertragsgenerierung und den Open-Data-Export.
Die ursprüngliche Excel-Zeilennummer ermöglicht die
Rückverfolgung zur Datenquelle.
"""
@dataclass
class Event:
    source_row: int
    event_id: str
    title: str
    week: int | None
    start_date: date | None
    end_date: date | None
    start_time: time | None
    end_time: time | None
    location: str | None
    capacity: int | None
    min_age: int | None
    max_age: int | None
    participant_fee: Decimal | None