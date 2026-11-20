"""
Hilfsfunktion für das Prüfprotokoll daten/pruefprotokoll.txt.

Jedes Skript schreibt seinen eigenen Abschnitt. Ein neuer Lauf ersetzt nur den
eigenen Abschnitt, die anderen bleiben stehen.
"""

from datetime import datetime
from pathlib import Path

DATEI = Path(__file__).resolve().parent.parent / "daten" / "pruefprotokoll.txt"
REIHENFOLGE = ["Rohdaten", "SQL", "SQL-Kommandozeile", "Excel", "Bericht", "Textprüfung"]


def abschnitt_schreiben(name, text):
    abschnitte = {}
    if DATEI.exists():
        aktuell = None
        for zeile in DATEI.read_text(encoding="utf-8").splitlines():
            if zeile.startswith("### "):
                aktuell = zeile[4:].split(" (Lauf")[0]
                abschnitte[aktuell] = [zeile]
            elif aktuell:
                abschnitte[aktuell].append(zeile)
    zeit = datetime.now().strftime("%d.%m.%Y %H:%M")
    abschnitte[name] = [f"### {name} (Lauf {zeit})", text.rstrip(), ""]
    kopf = ["Prüfprotokoll Controlling-Projekt Musterwerk Leinetal GmbH (fiktiv)",
            "Alle Daten sind fiktiv und mit Python erzeugt.", ""]
    namen = [n for n in REIHENFOLGE if n in abschnitte] + \
            [n for n in abschnitte if n not in REIHENFOLGE]
    inhalt = kopf + [z for n in namen for z in abschnitte[n]]
    DATEI.write_text("\n".join(inhalt).rstrip() + "\n", encoding="utf-8")
