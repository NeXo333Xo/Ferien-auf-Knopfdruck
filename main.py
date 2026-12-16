import sys
from pathlib import Path

from excel_import import load_events

def main():
    """Startet den Excel-Import und gibt die Anzahl sowie ausgewählte
    Informationen der eingelesenen Veranstaltungen im Terminal aus.
    Gefundene Fehler und Warnungen werden mit Excel-Zeilennummer
    aufgelistet. Dient der Überprüfung der Importfunktion.
    """
    file_path = (
        Path(__file__).parent
        / "Daten"
        / "Kalkulation_Herbst_2026_Beispieldatei.xlsm"
    )

    ergebnis = load_events(file_path)

    print(f"Anzahl Veranstaltungen: {len(ergebnis.veranstaltungen)}\n")

    for event in ergebnis.veranstaltungen:
        fee = (
            f"{event.participant_fee:.2f} €"
            if event.participant_fee is not None
            else "Keine Angabe"
        )

        print(
            f"Zeile {event.source_row}: "
            f"{event.event_id} | "
            f"{event.title} | "
            f"{fee}"
        )

    if ergebnis.probleme:
        print(
            f"\n{len(ergebnis.fehler)} Fehler, "
            f"{len(ergebnis.warnungen)} Warnungen:"
        )
        for problem in ergebnis.probleme:
            print(f"  {problem}")

    if ergebnis.fehler:
        sys.exit(1)


if __name__ == "__main__":
    main()