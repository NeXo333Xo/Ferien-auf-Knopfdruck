"""Gemeinsame Datenmodelle für das Ferienprogramm Wiesbaden.

Diese Modelle dienen als gemeinsame Grundlage für den Excel-Import,
das Dashboard (FastAPI), die Vertragsgenerierung und den
Open-Data-Export.
"""

from datetime import date, time
from decimal import Decimal

from pydantic import BaseModel


class Referent(BaseModel):
    """Kontaktdaten des Vertragspartners bzw. der ausführenden Person (VP1).

    Wird für die automatisierte Vertragserstellung benötigt; im
    öffentlichen Dashboard und im Open-Data-Export dürfen diese Felder
    nicht ausgegeben werden.
    """

    institution: str | None = None
    nachname: str | None = None
    vorname: str | None = None
    strasse: str | None = None
    plz: str | None = None
    wohnort: str | None = None
    telefon: str | None = None
    email: str | None = None


class Kostenaufstellung(BaseModel):
    """Kostenaufschlüsselung einer Veranstaltung für die Vertrags-PDF.

    Wird, wie Referent, nur für die Vertragserstellung benötigt und
    darf im öffentlichen Dashboard und Open-Data-Export nicht
    ausgegeben werden.
    """

    kosten_vertrag: Decimal | None = None
    honorar_pro_stunde: Decimal | None = None
    honorar_pro_tag: Decimal | None = None
    vor_und_nachbereitung: bool | None = None
    honorar_vor_und_nachbereitung: Decimal | None = None
    honorar_veranstaltungsdauer: Decimal | None = None
    material_brutto: Decimal | None = None
    sonstiges: Decimal | None = None
    raummiete: Decimal | None = None


class Event(BaseModel):
    """Repräsentiert eine einzelne Veranstaltung des Ferienprogramms.

    Die ursprüngliche Excel-Zeilennummer ermöglicht die Rückverfolgung
    zur Datenquelle. ``wer`` ist das Kürzel des zuständigen
    Vertragspartners und dient als Gruppierungsschlüssel, um aus
    mehreren Events den Jahresvertrag eines einzelnen Anbieters zu
    bauen.
    """

    source_row: int
    event_id: str
    title: str
    wer: str | None = None
    week: int | None = None
    status_vertrag: str | None = None
    start_date: date | None = None
    end_date: date | None = None
    start_time: time | None = None
    end_time: time | None = None
    location: str | None = None
    capacity: int | None = None
    min_age: int | None = None
    max_age: int | None = None
    participant_fee: Decimal | None = None
    kosten: Kostenaufstellung
    referent: Referent
