# Ferien auf Knopfdruck

[![CI](https://github.com/NeXo333Xo/Ferien-auf-Knopfdruck/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/NeXo333Xo/Ferien-auf-Knopfdruck/actions/workflows/ci.yml)
[![Coverage](https://codecov.io/gh/NeXo333Xo/Ferien-auf-Knopfdruck/branch/main/graph/badge.svg)](https://codecov.io/gh/NeXo333Xo/Ferien-auf-Knopfdruck)

## Projektbeschreibung

Dieses Projekt entsteht im Rahmen des Moduls Digital Government
an der Hochschule RheinMain in Zusammenarbeit mit der
Landeshauptstadt Wiesbaden.

Ziel des Projekts ist die Entwicklung eines Prototyps zur
automatisierten Verarbeitung des städtischen Ferienprogramms
auf Grundlage einer bestehenden Excel-Kalkulationsdatei.

## Projektziele

- Automatisierter Import der Veranstaltungsdaten aus Excel
- Interaktives Dashboard mit Such- und Filterfunktionen
- Automatisierte Erstellung bearbeitbarer Word-Verträge
- Bereitstellung eines eigenständig ausführbaren Vertragsprogramms
- Export öffentlicher Veranstaltungsdaten im CSV-Format

## Technologien

| Technologie | Verwendungszweck |
| --- | --- |
| Python | Programmiersprache |
| OpenPyXL | Excel-Datenverarbeitung |
| FastAPI | Webanwendung |
| React | Benutzeroberfläche |
| Pydantic | Datenmodell |
| DocxTemplate | Vertragsgenerierung |
| PyInstaller | Ausführbares Vertragsprogramm |
| Pytest | Automatisierte Tests |
| Git / GitHub | Versionsverwaltung |

## Voraussetzungen

- Python 3.14 (Python 3.12 wird übergangsweise weiterhin in der CI getestet)
- Git
- Eine geeignete Entwicklungsumgebung, z. B. Visual Studio Code

## Installation

### 1. Repository klonen

```bash
git clone https://github.com/NeXo333Xo/Ferien-auf-Knopfdruck
cd Ferien-auf-Knopfdruck
```

### 2. Virtuelle Umgebung erstellen

Windows (PowerShell):

```powershell
py -3.14 -m venv .venv
```

Linux / macOS:

```bash
python3.14 -m venv .venv
```

Wer bereits eine `.venv` mit Python 3.12 hat, löscht den Ordner
`.venv` und legt die Umgebung wie oben neu an.

### 3. Virtuelle Umgebung aktivieren

Windows (PowerShell):

```powershell
.venv\Scripts\Activate.ps1
```

Linux / macOS:

```bash
source .venv/bin/activate
```

### 4. Abhängigkeiten installieren

```bash
python -m pip install -r requirements.txt
```

### 5. Anwendung starten

```bash
python main.py
```

## Projektstruktur

```text
ferien-auf-knopfdruck/
├── data/
├── docs/
├── templates/
├── static/
├── contract_templates/
├── tests/
├── main.py
├── requirements.txt
├── .gitignore
└── README.md
```

## Datenschutz

Die ursprünglichen Excel-Dateien enthalten interne und teilweise
personenbezogene Informationen.

Vertrauliche Daten und Vertragsunterlagen dürfen nicht in das
GitHub-Repository aufgenommen werden. Für die Entwicklung
und Durchführung von Tests werden ausschließlich anonymisierte
oder synthetische Beispieldaten verwendet.

## Projektstatus

Das Projekt befindet sich aktuell in der Entwicklungsphase.

## Rahmenbedingungen

- Hochschule RheinMain
- Modul: Digital Government
- Open Data Hackathon 2026/27
- Challenge 9: Ferien auf Knopfdruck
- Kooperationspartner: Landeshauptstadt Wiesbaden
- Projektabgabe: 15.01.2027
- Ergebnispräsentation: 22.01.2027
