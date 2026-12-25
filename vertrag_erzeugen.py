"""Erstellt bearbeitbare Word-Vertragsentwürfe aus Veranstaltungsdaten.

Baut auf ``models.Event`` und ``excel_import.load_events`` auf. Veranstaltungen werden
nach Referent*in (Nachname und Vorname) gruppiert.
"""

from collections import defaultdict
from decimal import Decimal
import os
from pathlib import Path
import re
import tempfile
from zipfile import ZipFile

from docxtpl import DocxTemplate
from lxml import etree

from models import Event, ImportProblem, Referent

WORT_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WORT14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
KAESTCHEN_KENNUNGEN = (
    "partner_company",
    "partner_private",
    "protection_yes",
    "protection_no",
    "vat_7",
    "vat_19",
    "vat_not_liable",
    "vat_reason_coach",
    "vat_reason_small_business",
    "vat_reason_other",
    "staff_1_trainer",
    "staff_1_supervisor",
    "staff_2_trainer",
    "staff_2_supervisor",
    "staff_3_trainer",
    "staff_3_supervisor",
)
FERIEN_KATEGORIEN = ("ostern", "sommer", "herbst", "workshop")


def gruppiere_nach_id_woche_und_wer(
    veranstaltungen: list[Event],
) -> dict[tuple[str, int | None, str | None], list[Event]]:
    """Backup-Gruppierung nach ID-Nr., Woche und Wer.

    Gleiche ID-Nr. und Woche mit unterschiedlichen Wer-Werten werden
    als separate Verträge behandelt. Fehlendes Wer verwirft keine
    Veranstaltung.
    """
    gruppiert: dict[tuple[str, int | None, str | None], list[Event]] = (
        defaultdict(list)
    )

    for veranstaltung in veranstaltungen:
        gruppiert[
            (veranstaltung.event_id, veranstaltung.week, veranstaltung.wer)
        ].append(veranstaltung)

    return gruppiert


def _vergleichswert(text: str | None) -> str:
    """Macht Texte unabhängig von Groß-/Kleinschreibung und Leerzeichen."""
    return " ".join((text or "").split()).casefold()


def gruppiere_nach_referent(
    veranstaltungen: list[Event],
) -> dict[tuple[str, ...], list[Event]]:
    """Gruppiert alle Veranstaltungen einer Person zu einem Vertrag.

    Maßgeblich sind Nachname und Vorname (Spalten AQ und AR). Fehlen
    beide, wird nach ID-Nr. und Wer gruppiert, damit nicht verschiedene
    unbekannte Personen im selben Vertrag landen.
    """
    gruppiert: dict[tuple[str, ...], list[Event]] = defaultdict(list)

    for veranstaltung in veranstaltungen:
        name = (
            _vergleichswert(veranstaltung.referent.nachname),
            _vergleichswert(veranstaltung.referent.vorname),
        )
        schluessel = (
            ("referent", *name)
            if any(name)
            else ("id_wer", veranstaltung.event_id, veranstaltung.wer or "")
        )
        gruppiert[schluessel].append(veranstaltung)

    return gruppiert


def pruefe_vertragspartner(
    veranstaltungen: list[Event],
) -> list[ImportProblem]:
    """Warnt, wenn gleichnamige Referent*innen abweichende Daten haben.

    Der Vertrag übernimmt die Angaben der ersten Zeile. Abweichungen
    können ein Tippfehler sein oder zwei verschiedene Personen.
    """
    probleme: list[ImportProblem] = []

    for gruppe in gruppiere_nach_referent(veranstaltungen).values():
        erste = gruppe[0]
        for veranstaltung in gruppe[1:]:
            abweichend = [
                feld
                for feld in Referent.model_fields
                if _vergleichswert(getattr(veranstaltung.referent, feld))
                != _vergleichswert(getattr(erste.referent, feld))
            ]
            if abweichend:
                probleme.append(
                    ImportProblem(
                        zeile=veranstaltung.source_row,
                        feld="Referent",
                        meldung=(
                            f"Angaben weichen von Zeile {erste.source_row} "
                            f"ab ({', '.join(abweichend)}). Der Vertrag "
                            f"verwendet die Angaben aus Zeile "
                            f"{erste.source_row}."
                        ),
                        stufe="Warnung",
                    )
                )

    return probleme


def _formatiere_betrag(betrag: Decimal | int) -> str:
    return f"{betrag:,.2f}".replace(",", "X").replace(".", ",").replace(
        "X", "."
    )


def _summe_oder_none(betraege: list[Decimal | None]) -> Decimal | None:
    vorhandene_betraege = [betrag for betrag in betraege if betrag is not None]
    return sum(vorhandene_betraege, Decimal("0")) if vorhandene_betraege else None


def _kosten_gesamt(veranstaltung: Event) -> Decimal | None:
    kosten = veranstaltung.kosten
    if kosten.kosten_vertrag is not None:
        return kosten.kosten_vertrag
    return _summe_oder_none(
        [
            kosten.honorar_vor_und_nachbereitung,
            kosten.honorar_veranstaltungsdauer,
            kosten.material_brutto,
            kosten.raummiete,
            kosten.sonstiges,
        ]
    )


def _angebotsname(veranstaltung: Event) -> str:
    """Setzt Ferien und Woche vor den Titel, z. B. "Ostern 1 / Töpfern"."""
    if veranstaltung.ferienzeitraum is None:
        if veranstaltung.week is None:
            return veranstaltung.title
        return f"{veranstaltung.title} / Woche {veranstaltung.week}"

    abschnitt = veranstaltung.ferienzeitraum.capitalize()
    if veranstaltung.week is not None:
        abschnitt += f" {veranstaltung.week}"
    return f"{abschnitt} / {veranstaltung.title}"


def _baue_kostenaufstellung(
    veranstaltungen: list[Event],
) -> dict[str, dict[str, str]]:
    kostenarten = ("honorar", "material", "raummiete", "sonstiges", "summe")
    werte: dict[str, dict[str, list[Decimal | None]]] = {
        ferien: {kostenart: [] for kostenart in kostenarten}
        for ferien in FERIEN_KATEGORIEN
    }

    for veranstaltung in veranstaltungen:
        ferien = veranstaltung.ferienzeitraum
        if ferien is None:
            continue

        kosten = veranstaltung.kosten
        werte[ferien]["honorar"].append(
            _summe_oder_none(
                [
                    kosten.honorar_vor_und_nachbereitung,
                    kosten.honorar_veranstaltungsdauer,
                ]
            )
        )
        werte[ferien]["material"].append(kosten.material_brutto)
        werte[ferien]["raummiete"].append(kosten.raummiete)
        werte[ferien]["sonstiges"].append(kosten.sonstiges)
        werte[ferien]["summe"].append(_kosten_gesamt(veranstaltung))

    aufstellung: dict[str, dict[str, str]] = {}
    for ferien, kostenwerte in werte.items():
        aufstellung[ferien] = {}
        for kostenart, betraege in kostenwerte.items():
            betrag = _summe_oder_none(betraege)
            aufstellung[ferien][kostenart] = (
                _formatiere_betrag(betrag) if betrag is not None else "-"
            )
    return aufstellung


def baue_vorlagenkontext(
    vertragsveranstaltungen: list[Event],
) -> dict:
    """Baut den Jinja-Kontext für den Jahresvertrag einer Person.

    Nimmt Institution/Referent-Kontaktdaten von der ersten Veranstaltung
    der Gruppe; Abweichungen meldet pruefe_vertragspartner.
    Summiert "Kosten (Vertrag)" innerhalb dieser Gruppe.
    """
    referent = vertragsveranstaltungen[0].referent

    veranstaltungen_fuer_vorlage = [
        {
            "name": _angebotsname(veranstaltung),
            "datum": (
                f"{veranstaltung.start_date:%d.%m.%Y} - "
                f"{veranstaltung.end_date:%d.%m.%Y}"
                if veranstaltung.start_date and veranstaltung.end_date
                else "n. a."
            ),
            "uhrzeit": (
                f"{veranstaltung.start_time:%H:%M} - "
                f"{veranstaltung.end_time:%H:%M}"
                if veranstaltung.start_time and veranstaltung.end_time
                else "n. a."
            ),
            "ort": veranstaltung.location or "n. a.",
            "fruehbetreuung": (
                "Ja"
                if veranstaltung.early_care is True
                else "Nein"
                if veranstaltung.early_care is False
                else "-"
            ),
            "max_tn": (
                str(veranstaltung.capacity)
                if veranstaltung.capacity is not None
                else "-"
            ),
            "alter_tn": (
                f"{veranstaltung.min_age if veranstaltung.min_age is not None else '-'}"
                f" - "
                f"{veranstaltung.max_age if veranstaltung.max_age is not None else '-'}"
                if (
                    veranstaltung.min_age is not None
                    or veranstaltung.max_age is not None
                )
                else "-"
            ),
            "betrag": (
                _formatiere_betrag(_kosten_gesamt(veranstaltung))
                if _kosten_gesamt(veranstaltung) is not None
                else "0,00"
            ),
        }
        for veranstaltung in vertragsveranstaltungen
    ]

    summe = sum(
        (
            _kosten_gesamt(veranstaltung) or Decimal("0")
            for veranstaltung in vertragsveranstaltungen
        ),
        Decimal("0"),
    )
    orte = {
        veranstaltung.location.strip()
        for veranstaltung in vertragsveranstaltungen
        if veranstaltung.location and veranstaltung.location.strip()
    }
    essenzustaendigkeiten = {
        veranstaltung.kosten.essen_zustaendigkeit.strip()
        for veranstaltung in vertragsveranstaltungen
        if veranstaltung.kosten.essen_zustaendigkeit
        and veranstaltung.kosten.essen_zustaendigkeit.strip() not in {"0"}
    }
    essen_anzahl = sum(
        veranstaltung.kosten.essen_anzahl_gesamt or 0
        for veranstaltung in vertragsveranstaltungen
    )
    def betreuungsangabe(feld: str, bezeichnung: str) -> str | None:
        anzahlwerte = {
            getattr(veranstaltung.kosten, feld)
            for veranstaltung in vertragsveranstaltungen
            if getattr(veranstaltung.kosten, feld) is not None
        }
        if not anzahlwerte or anzahlwerte == {0}:
            return None
        if len(anzahlwerte) == 1:
            return f"{next(iter(anzahlwerte))} {bezeichnung}"
        return (
            "Je nach Veranstaltung: "
            + ", ".join(str(wert) for wert in sorted(anzahlwerte))
            + f" {bezeichnung}"
        )

    betreuungsteile = [
        angabe
        for angabe in (
            betreuungsangabe(
                "betreuung_ferienprogramm",
                "Betreuungskräfte aus dem Ferienprogramm",
            ),
            betreuungsangabe("betreuung_extern", "externe Betreuungskräfte"),
        )
        if angabe is not None
    ]
    mittagessen = (
        "Je nach Veranstaltung: " + ", ".join(sorted(essenzustaendigkeiten))
        if len(essenzustaendigkeiten) > 1
        else next(iter(essenzustaendigkeiten), None)
    )
    if mittagessen and essen_anzahl:
        mittagessen = f"{essen_anzahl} Essen; {mittagessen}"
    elif mittagessen is None:
        mittagessen = (
            f"{essen_anzahl} Essen; Zuständigkeit nicht angegeben"
            if essen_anzahl
            else "Kein Mittagessen"
        )

    return {
        "vertragspartner": (
            " ".join(filter(None, (referent.vorname, referent.nachname)))
            or referent.institution
            or ""
        ),
        "institution": referent.institution or "",
        "nachname": referent.nachname or "",
        "vorname": referent.vorname or "",
        "strasse": referent.strasse or "",
        "plz": referent.plz or "",
        "wohnort": referent.wohnort or "",
        "telefon": referent.telefon or "",
        "email": referent.email or "",
        "ist_firma": (
            True
            if referent.institution
            else False
            if referent.vorname or referent.nachname
            else None
        ),
        "workshops": veranstaltungen_fuer_vorlage,
        "summe": _formatiere_betrag(summe),
        "kosten": _baue_kostenaufstellung(vertragsveranstaltungen),
        "veranstaltungsort": (
            next(iter(orte))
            if len(orte) == 1
            else "Siehe Veranstaltungstabelle"
            if orte
            else "Nach Absprache zwischen VP1 und VP2"
        ),
        "mittagessen": mittagessen,
        "betreuungspersonal": (
            "; ".join(betreuungsteile)
            if betreuungsteile
            else "VP2 stellt zusätzlich Betreuungspersonal zur Verfügung."
        ),
        "mwst": None,
        "schutzkonzept_vorhanden": None,
        "personal": [],
    }


def _bereinige_dateinamensbestandteil(wert: str) -> str:
    return re.sub(r"[^\w.-]+", "_", wert).strip("._") or "unbekannt"


def _dateiname_ohne_endung(veranstaltung: Event) -> str:
    referent = veranstaltung.referent
    name = "_".join(filter(None, (referent.nachname, referent.vorname)))
    if name:
        return f"Vertrag_{_bereinige_dateinamensbestandteil(name)}_2026"

    event_id = _bereinige_dateinamensbestandteil(veranstaltung.event_id)
    wer = _bereinige_dateinamensbestandteil(veranstaltung.wer or "ohne_Wer")
    return f"Vertrag_ID_{event_id}_Wer_{wer}_2026"


def _kaestchenzustaende(kontext: dict) -> dict[str, bool]:
    zustaende = dict.fromkeys(KAESTCHEN_KENNUNGEN, False)

    ist_firma = kontext.get("ist_firma")
    zustaende["partner_company"] = ist_firma is True
    zustaende["partner_private"] = ist_firma is False

    schutzkonzept = kontext.get("schutzkonzept_vorhanden")
    zustaende["protection_yes"] = schutzkonzept is True
    zustaende["protection_no"] = schutzkonzept is False

    mwst = kontext.get("mwst")
    mwst_grund = kontext.get("mwst_grund")
    zustaende["vat_7"] = mwst == 7
    zustaende["vat_19"] = mwst == 19
    zustaende["vat_not_liable"] = mwst == 0 or mwst_grund in {
        "uebungsleiter",
        "kleinunternehmer",
        "sonstige",
    }
    zustaende["vat_reason_coach"] = mwst_grund == "uebungsleiter"
    zustaende["vat_reason_small_business"] = mwst_grund == "kleinunternehmer"
    zustaende["vat_reason_other"] = mwst_grund == "sonstige"

    personal = kontext.get("personal") or []
    for nummer in range(3):
        person = personal[nummer] if nummer < len(personal) else {}
        rolle = person.get("rolle") if isinstance(person, dict) else None
        zustaende[f"staff_{nummer + 1}_trainer"] = rolle == "referent"
        zustaende[f"staff_{nummer + 1}_supervisor"] = rolle == "betreuer"

    return zustaende


def _setze_kaestchenzustaende(
    docx_pfad: str | Path,
    kontext: dict,
) -> None:
    """Setzt die Zustände gekennzeichneter Word-Kästchen."""
    docx_pfad = Path(docx_pfad)
    urspruengliche_berechtigungen = docx_pfad.stat().st_mode & 0o777
    zustaende = _kaestchenzustaende(kontext)
    wort_ns = f"{{{WORT_NS}}}"
    wort14_ns = f"{{{WORT14_NS}}}"
    namensraeume = {"w": WORT_NS, "w14": WORT14_NS}

    with ZipFile(docx_pfad) as quelle:
        zip_eintraege = [
            (eintrag, quelle.read(eintrag.filename))
            for eintrag in quelle.infolist()
        ]

    gefunden: set[str] = set()
    aktualisierte_eintraege = []
    for eintrag, inhalt in zip_eintraege:
        if eintrag.filename == "word/document.xml":
            wurzel = etree.fromstring(inhalt)
            for kaestchen in wurzel.xpath(
                ".//w:sdt[w:sdtPr/w14:checkbox]", namespaces=namensraeume
            ):
                kennzeichnung = kaestchen.find(
                    f"./{wort_ns}sdtPr/{wort_ns}tag"
                )
                if kennzeichnung is None:
                    raise ValueError("Word-Checkbox ohne Kennzeichnung gefunden.")
                kennung = kennzeichnung.get(f"{wort_ns}val")
                if kennung not in zustaende:
                    raise ValueError(
                        f"Unbekannte Word-Checkbox-Kennung: {kennung}"
                    )
                if kennung in gefunden:
                    raise ValueError(
                        f"Doppelte Word-Checkbox-Kennung: {kennung}"
                    )
                gefunden.add(kennung)

                kaestcheneigenschaften = kaestchen.find(
                    f"./{wort_ns}sdtPr/{wort14_ns}checkbox"
                )
                eigenschaften = kaestchen.find(f"./{wort_ns}sdtPr")
                if eigenschaften is None or kaestcheneigenschaften is None:
                    raise ValueError(
                        f"Checkbox {kennung} hat keine Eigenschaften."
                    )
                if eigenschaften.index(kennzeichnung) > eigenschaften.index(
                    kaestcheneigenschaften
                ):
                    raise ValueError(
                        f"Word-Checkbox {kennung} hat eine ungültige "
                        "Eigenschaften-Reihenfolge."
                    )
                markiert = kaestcheneigenschaften.find(
                    f"{wort14_ns}checked"
                )
                if markiert is None:
                    raise ValueError(
                        f"Checkbox {kennung} hat keinen Status-Knoten."
                    )
                ist_markiert = zustaende[kennung]
                markiert.set(
                    f"{wort14_ns}val", "1" if ist_markiert else "0"
                )

                symbolname = (
                    "checkedState" if ist_markiert else "uncheckedState"
                )
                symbolstatus = kaestcheneigenschaften.find(
                    f"{wort14_ns}{symbolname}"
                )
                anzeigetext = kaestchen.find(
                    f"./{wort_ns}sdtContent//{wort_ns}t"
                )
                if symbolstatus is None or anzeigetext is None:
                    raise ValueError(
                        f"Checkbox {kennung} hat keine Anzeigezeichen."
                    )
                anzeigetext.text = chr(
                    int(symbolstatus.get(f"{wort14_ns}val"), 16)
                )

            fehlend = set(KAESTCHEN_KENNUNGEN) - gefunden
            if fehlend:
                raise ValueError(
                    "Vorlage enthält nicht alle erwarteten Checkboxen: "
                    + ", ".join(sorted(fehlend))
                )
            inhalt = etree.tostring(
                wurzel,
                xml_declaration=True,
                encoding="UTF-8",
                standalone=True,
            )
        aktualisierte_eintraege.append((eintrag, inhalt))

    with tempfile.NamedTemporaryFile(
        dir=docx_pfad.parent, suffix=".docx", delete=False
    ) as temporaere_datei:
        temporaerer_pfad = Path(temporaere_datei.name)

    try:
        with ZipFile(temporaerer_pfad, "w") as ziel:
            for eintrag, inhalt in aktualisierte_eintraege:
                ziel.writestr(eintrag, inhalt)
        temporaerer_pfad.chmod(urspruengliche_berechtigungen)
        os.replace(temporaerer_pfad, docx_pfad)
    finally:
        if temporaerer_pfad.exists():
            temporaerer_pfad.unlink()


def erzeuge_vertraege(
    veranstaltungen: list[Event],
    vorlagenpfad: str | Path,
    ausgabeordner: str | Path,
) -> list[Path]:
    """Erzeugt für jede*n Referent*in einen Word-Jahresvertrag.

    Gibt die Liste der erzeugten Dateipfade zurück.
    """
    ausgabeordner = Path(ausgabeordner)
    ausgabeordner.mkdir(parents=True, exist_ok=True)

    gruppiert = gruppiere_nach_referent(veranstaltungen)
    erstellte_dateien: list[Path] = []
    vergebene_namen: set[str] = set()

    for vertragsveranstaltungen in gruppiert.values():
        kontext = baue_vorlagenkontext(vertragsveranstaltungen)

        dokument = DocxTemplate(vorlagenpfad)
        dokument.render(kontext)

        basisname = _dateiname_ohne_endung(vertragsveranstaltungen[0])
        dateiname = basisname
        nummer = 2
        # Bereinigte Namen können gleich sein: nie einen Vertrag überschreiben.
        while dateiname.casefold() in vergebene_namen:
            dateiname = f"{basisname}_{nummer}"
            nummer += 1
        vergebene_namen.add(dateiname.casefold())
        ausgabepfad = ausgabeordner / f"{dateiname}.docx"
        dokument.save(ausgabepfad)
        _setze_kaestchenzustaende(ausgabepfad, kontext)
        erstellte_dateien.append(ausgabepfad)

    return erstellte_dateien


if __name__ == "__main__":
    from excel_import import load_events

    projektordner = Path(__file__).parent
    importergebnis = load_events(
        projektordner
        / "Daten"
        / "Kalkulation_Herbst_2026_Beispieldatei.xlsm"
    )
    for problem in importergebnis.probleme:
        print(problem)

    veranstaltungen = importergebnis.veranstaltungen
    for problem in pruefe_vertragspartner(veranstaltungen):
        print(problem)
    erstellte_dateien = erzeuge_vertraege(
        veranstaltungen,
        vorlagenpfad=projektordner
        / "vertrag_vorlagen"
        / "word_vorlage_2.docx",
        ausgabeordner=projektordner / "output" / "vertraege",
    )

    for pfad in erstellte_dateien:
        print(f"Erstellt: {pfad}")
