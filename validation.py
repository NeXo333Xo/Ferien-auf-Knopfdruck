"""Plausibilitätsprüfung für eingelesene Veranstaltungen.

Geprüft werden hier die Zusammenhänge zwischen bereits konvertierten
Feldern (Datum, Uhrzeit, Alter, Beträge). Die Prüfung auf ungültige
Rohwerte (z. B. Text in einer Zahlenspalte) passiert beim Konvertieren
in excel_import.py.
"""

from models import Event, ImportProblem

# Altersgrenzen gelten als plausibel zwischen 0 und 99 Jahren.
MIN_PLAUSIBLES_ALTER = 0
MAX_PLAUSIBLES_ALTER = 99

def pruefe_veranstaltung(event: Event) -> list[ImportProblem]:
    """Prüft ein Event auf fachliche Plausibilität und gibt alle
    gefundenen Probleme zurück (leere Liste = alles in Ordnung).
    """
    probleme: list[ImportProblem] = []

    def melde_fehler(feld: str, meldung: str) -> None:
        probleme.append(
            ImportProblem(
                zeile=event.source_row, feld=feld, meldung=meldung
            )
        )


    # Veranstaltungsbeginn / -ende
    if(
        event.start_date is not None
        and event.end_date is not None
        and event.end_date < event.start_date
    ):
        melde_fehler(
            "Datum Ende",
            f"Das Ende ({event.end_date:%d.%m.%Y}) liegt vor dem "
            f"Beginn ({event.start_date:%d.%m.%Y}).",
        )

    # Uhrzeiten nur bei eintägigen Veranstaltungen vergleichen:
    # Bei mehrtägigen (z. B. Übernachtung) darf "bis" früher sein.
    single_day = (
        event.end_date is None or event.end_date == event.start_date
    )
    if(
        single_day
        and event.start_time is not None
        and event.end_time is not None
        and event.end_time <= event.start_time
    ):
        melde_fehler(
            "Uhrzeit bis",
            f"Die Endzeit ({event.end_time:%H:%M}) liegt nicht nach "
            f"der Startzeit ({event.start_time:%H:%M}).", 
        )

    # Altersgrenzen
    for feld, age in (
        ("Alter von", event.min_age),
        ("Alter bis", event.max_age),
    ):
        if age is not None and not (
            MIN_PLAUSIBLES_ALTER <= age <= MAX_PLAUSIBLES_ALTER
        ):
            melde_fehler(
                feld,
                f"Alter {age} ist unplausibel (erlaubt: "
                f"{MIN_PLAUSIBLES_ALTER}-{MAX_PLAUSIBLES_ALTER}).",
            )

    if(
        event.min_age is not None
        and event.max_age is not None
        and event.min_age > event.max_age
    ):
        melde_fehler(
            "Alter von",
            f"Mindestalter ({event.min_age}) ist größer als "
            f"Höchstalter ({event.max_age}).",
        )
        
    # Negative Werte
    if event.capacity is not None and event.capacity < 0:
        melde_fehler("Anzahl TN", f"Teilnehmerzahl ist negativ ({event.capacity}).")

    if event.participant_fee is not None and event.participant_fee < 0:
        melde_fehler(
            "TN-Gebühr",
            f"Teilnehmergebühr ist negativ ({event.participant_fee}).",
        )

    return probleme