"""
Stichprobe: Umsatz, DB I und EBIT für Januar, Juni und Oktober 2026 im Excel-Modell
gegen die View v_kpi in daten/controlling.db.

Das Excel-Modell muss vorher berechnet und gespeichert sein, sonst fehlen die Werte.
Möglichkeiten:
  in Excel öffnen und speichern, oder
  soffice --headless --calc --convert-to xlsx --outdir <ordner> excel/Controlling_Modell_Musterwerk.xlsx
Aufruf: python python/07_excel_abgleich.py [Pfad zur berechneten Datei]
"""

import sqlite3
import sys
from pathlib import Path

from openpyxl import load_workbook

from protokoll import abschnitt_schreiben

BASIS = Path(__file__).resolve().parent.parent
DATEI = Path(sys.argv[1]) if len(sys.argv) > 1 else BASIS / "excel" / "Controlling_Modell_Musterwerk.xlsx"
DB = BASIS / "daten" / "controlling.db"
MONATE = (1, 6, 10)

wb = load_workbook(DATEI, data_only=True)
ws = wb["DB-Rechnung"]

# Tabellen in der DB-Rechnung über die Überschriften finden
tabellen = {}
for zeile in range(1, ws.max_row + 1):
    wert = ws.cell(zeile, 1).value
    if wert in ("Plan 2026", "Ist 2026 und Forecast"):
        tabellen["Plan" if wert == "Plan 2026" else "Ist"] = zeile + 4  # erste Monatszeile

# Ohne berechnete Werte (frisch aus 06_excel_erstellen.py) sind alle Formelzellen leer.
# Dann mit klarer Meldung abbrechen statt mit einem Fehler beim Rechnen.
erste_zelle = ws.cell(min(tabellen.values()), 3).value if tabellen else None
if erste_zelle is None:
    print("\n".join([
        f"{DATEI.name} enthält keine berechneten Werte. Die Datei kommt direkt aus 06_excel_erstellen.py.",
        "Bitte einmal in Excel öffnen und speichern, oder mit LibreOffice berechnen:",
        "  soffice --headless --calc --convert-to xlsx --outdir excel/berechnet "
        "excel/Controlling_Modell_Musterwerk.xlsx",
        "  python python/07_excel_abgleich.py excel/berechnet/Controlling_Modell_Musterwerk.xlsx",
    ]))
    sys.exit(1)

con = sqlite3.connect(DB)
zeilen = [f"Datei: {DATEI.name}",
          f"{'Quelle':<11}{'Monat':>6}{'Größe':>8}{'SQL':>16}{'Excel/Bericht':>16}{'Differenz':>12}  Ergebnis"]
fehler = 0
for szenario, erste in tabellen.items():
    for m in MONATE:
        r = erste + m - 1
        excel = {
            "Umsatz": sum(ws.cell(r, c).value for c in (3, 9, 15)),
            "DB I": ws.cell(r, 21).value,
            "EBIT": ws.cell(r, 25).value,
        }
        sql = dict(zip(["Umsatz", "DB I", "EBIT"], con.execute(
            "SELECT umsatz, db1, ebit FROM v_kpi WHERE jahr = 2026 AND monat = ? AND szenario = ?",
            (m, szenario)).fetchone()))
        for groesse in ("Umsatz", "DB I", "EBIT"):
            diff = excel[groesse] - sql[groesse]
            ok = abs(diff) < 1
            fehler += not ok
            zeilen.append(f"{'Excel ' + szenario:<11}{m:>6}{groesse:>8}{sql[groesse]:>16,.0f}{excel[groesse]:>16,.0f}"
                          f"{diff:>12,.2f}  {'OK' if ok else 'FEHLER'}")

# Dritter Abgleich: Kennzahlentabelle im Monatsbericht (Oktober und YTD, in T€) und die Tabelle
# Ausgewählte Monate (Januar, Juni, Oktober, in T€) gegen v_kpi.
BERICHT = BASIS / "bericht" / "Monatsbericht_2026-10.md"
SPALTEN = {"Okt": 1, "YTD": 5}


def tsd_lesen(text):
    return int(text.replace("\u00a0", " ").replace("T€", "").replace(".", "").strip())


if BERICHT.exists():
    sql_okt = con.execute("SELECT umsatz, db1, ebit FROM v_kpi WHERE jahr = 2026 AND monat = 10 "
                          "AND szenario = 'Ist'").fetchone()
    sql_ytd = con.execute("SELECT SUM(umsatz), SUM(db1), SUM(ebit) FROM v_kpi WHERE jahr = 2026 "
                          "AND monat <= 10 AND szenario = 'Ist'").fetchone()
    sql_werte = {"Okt": dict(zip(["Umsatz", "DB I", "EBIT"], sql_okt)),
                 "YTD": dict(zip(["Umsatz", "DB I", "EBIT"], sql_ytd))}
    gefunden = 0
    for zeile_md in BERICHT.read_text(encoding="utf-8").splitlines():
        teile = [t.strip() for t in zeile_md.strip().strip("|").split("|")]
        if len(teile) == 10 and teile[0] in ("Umsatz", "DB I", "EBIT"):
            for zeitraum, spalte_nr in SPALTEN.items():
                gefunden += 1
                b = tsd_lesen(teile[spalte_nr])
                s = sql_werte[zeitraum][teile[0]] / 1000
                ok = abs(b - s) <= 0.5
                fehler += not ok
                zeilen.append(f"{'Bericht':<11}{zeitraum:>6}{teile[0]:>8}{s:>14,.0f}T€{b:>14,.0f}T€"
                              f"{b - s:>12,.2f}  {'OK' if ok else 'FEHLER'}")
    if gefunden != 6:
        fehler += 1
        zeilen.append(f"Kennzahlentabelle im Bericht unvollständig ({gefunden} von 6 Werten)")

    # Tabelle Ausgewählte Monate: Spalten Umsatz Ist (1), DB I Ist (3), EBIT Ist (5)
    monate = {"Januar": 1, "Juni": 6, "Oktober": 10}
    gefunden = 0
    for zeile_md in BERICHT.read_text(encoding="utf-8").splitlines():
        teile = [t.strip() for t in zeile_md.strip().strip("|").split("|")]
        if len(teile) == 7 and teile[0] in monate:
            sql_m = dict(zip(["Umsatz", "DB I", "EBIT"], con.execute(
                "SELECT umsatz, db1, ebit FROM v_kpi WHERE jahr = 2026 AND monat = ? AND szenario = 'Ist'",
                (monate[teile[0]],)).fetchone()))
            for groesse, spalte_nr in (("Umsatz", 1), ("DB I", 3), ("EBIT", 5)):
                gefunden += 1
                b = tsd_lesen(teile[spalte_nr])
                s = sql_m[groesse] / 1000
                ok = abs(b - s) <= 0.5
                fehler += not ok
                zeilen.append(f"{'Bericht':<11}{teile[0][:3]:>6}{groesse:>8}{s:>14,.0f}T€{b:>14,.0f}T€"
                              f"{b - s:>12,.2f}  {'OK' if ok else 'FEHLER'}")
    if gefunden != 9:
        fehler += 1
        zeilen.append(f"Tabelle Ausgewählte Monate im Bericht unvollständig ({gefunden} von 9 Werten)")
else:
    zeilen.append("Monatsbericht nicht gefunden, Abgleich Bericht übersprungen")

# Zusätzlich: Preis, Volumen, Mix YTD gegen v_abweichungen
wa = wb["Abweichungen"]
for zeile in range(1, wa.max_row + 1):
    if wa.cell(zeile, 2).value == "Summe YTD":
        excel_ab = [wa.cell(zeile, c).value for c in (26, 27, 28, 29)]
        break
sql_ab = con.execute("""SELECT SUM(preisabweichung), SUM(volumenabweichung), SUM(mixabweichung),
                        SUM(gesamtabweichung) FROM v_abweichungen WHERE jahr = 2026""").fetchone()
for name, e, s in zip(["Preis", "Volumen", "Mix", "Gesamt"], excel_ab, sql_ab):
    diff = e - s
    ok = abs(diff) < 1
    fehler += not ok
    zeilen.append(f"{'Excel YTD':<11}{'':>6}{name:>8}{s:>16,.0f}{e:>16,.0f}{diff:>12,.2f}  {'OK' if ok else 'FEHLER'}")

# Kontrollzellen im Deckblatt
wd = wb["Deckblatt"]
gesamt = [wd.cell(r, 3).value for r in range(1, wd.max_row + 1) if wd.cell(r, 1).value == "Gesamtergebnis"]
zeilen.append(f"Deckblatt Gesamtergebnis der Kontrollzellen: {gesamt[0] if gesamt else 'nicht gefunden'}")
if not gesamt or gesamt[0] != "Alle Kontrollen OK":
    fehler += 1
zeilen.append(f"Fehler: {fehler}")
text = "\n".join(zeilen)
print(text)
abschnitt_schreiben("Excel", text)
