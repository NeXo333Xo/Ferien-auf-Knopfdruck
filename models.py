"""Gemeinsame Datenmodelle für das Ferienprogramm Wiesbaden.

Diese Modelle dienen als gemeinsame Grundlage für den Excel-Import,
das Dashboard (FastAPI), die Vertragsgenerierung und den
Open-Data-Export.
"""

from datetime import date, time
from decimal import Decimal
from typing import Literal

from pydantic import BaseModel, Field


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
    betreuungskosten: Decimal | None = None
    betreuung_stunden_taeglich: Decimal | None = None
    betreuung_ferienprogramm: int | None = None
    betreuung_extern: int | None = None
    essen_kosten: Decimal | None = None
    essen_anzahl_referenten: int | None = None
    essen_anzahl_gesamt: int | None = None
    essen_preis_pro_essen: Decimal | None = None
    essen_zustaendigkeit: str | None = None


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
    ferienzeitraum: Literal["ostern", "sommer", "herbst", "workshop"] | None = None
    status_vertrag: str | None = None
    start_date: date | None = None
    end_date: date | None = None
    start_time: time | None = None
    end_time: time | None = None
    location: str | None = None
    early_care: bool | None = None
    capacity: int | None = None
    min_age: int | None = None
    max_age: int | None = None
    participant_fee: Decimal | None = None
    kosten: Kostenaufstellung
    referent: Referent


class ImportProblem(BaseModel):
    """Ein beim Excel-Import gefundenes Problem (Fehler oder Warnung).

    ``zeile`` ist die Zeilennummer in der Excel-Datei, ``feld`` die
    Spaltenüberschrift der betroffenen Spalte.
    """

    zeile: int
    feld: str
    meldung: str
    stufe: Literal["Fehler", "Warnung"] = "Fehler"

    def __str__(self) -> str:
        return(
            f"[{self.stufe}] Zeile {self.zeile}, "
            f"{self.feld}: {self.meldung}"
        )


class ImportErgebnis(BaseModel):
    """Ergebnis des Excel-Imports: fehlerfreie Veranstaltungen plus
    alle gefundenen Probleme. Zeilen mit mindestens einem Fehler
    landen nicht in ``veranstaltungen``.
    """

    veranstaltungen: list[Event] = Field(default_factory=list)
    probleme: list[ImportProblem] = Field(default_factory=list)

    @property
    def fehler(self) -> list[ImportProblem]:
        return [i for i in self.probleme if i.stufe == "Fehler"]

    @property
    def warnungen(self) -> list[ImportProblem]:
        return [i for i in self.probleme if i.stufe == "Warnung"]