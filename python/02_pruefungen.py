"""
Plausibilitätsprüfungen für die erzeugten Daten der Musterwerk Leinetal GmbH (fiktiv).

Jede Prüfung gibt OK oder FEHLER aus. Am Ende steht die Anzahl der Fehler.
"""

from pathlib import Path

import numpy as np
import pandas as pd

BASIS = Path(__file__).resolve().parent.parent
ROH = BASIS / "daten" / "roh"
EXCEL = BASIS / "excel" / "Controlling_Modell_Musterwerk.xlsx"


def runden(wert):
    return np.floor(np.asarray(wert, dtype=float) + 0.5 + 1e-9)


umsatz = pd.read_csv(ROH / "fakt_umsatz.csv")
kosten = pd.read_csv(ROH / "fakt_kosten.csv")
personal = pd.read_csv(ROH / "fakt_personal.csv")
kunden = pd.read_csv(ROH / "dim_kunde.csv")
annahmen = pd.read_csv(ROH / "annahmen_plan_2026.csv", dtype={"schluessel": str})

for df in (umsatz, kosten, personal):
    df["jahr"] = df["datum"].str[:4].astype(int)
    df["monat"] = df["datum"].str[5:7].astype(int)

ergebnisse = []


def pruefen(name, bedingung, detail):
    ergebnisse.append((name, "OK" if bedingung else "FEHLER", detail))


def wert(parameter, schluessel=""):
    zeile = annahmen[(annahmen["parameter"] == parameter) &
                     (annahmen["schluessel"].fillna("") == str(schluessel))]
    return float(zeile["wert"].iloc[0])


# 1 Umsatz 2026 Ist plus Forecast im Zielbereich
u26 = umsatz[(umsatz["jahr"] == 2026) & (umsatz["szenario"].isin(["Ist", "Forecast"]))]
summe = u26["umsatz"].sum()
pruefen("Umsatz 2026 Ist plus Forecast zwischen 40 und 50 Mio. Euro",
        40e6 <= summe <= 50e6, f"{summe:,.0f} Euro")

# 2 Keine negativen Mengen und Beträge
pruefen("Keine negativen Mengen", (umsatz["menge"] >= 0).all(),
        f"kleinste Menge {umsatz['menge'].min()}")
pruefen("Keine negativen Kosten", (kosten["betrag"] >= 0).all(),
        f"kleinster Betrag {kosten['betrag'].min()}")

# 3 Großkunden zwischen 38 und 42 % des Umsatzes
mit_kunde = u26.merge(kunden, on="kunde_id")
anteil = mit_kunde.loc[mit_kunde["ist_grosskunde"] == 1, "umsatz"].sum() / summe
pruefen("Großkunden zwischen 38 und 42 % Umsatz 2026", 0.38 <= anteil <= 0.42,
        f"{anteil:.1%}")

# 4 Plan-Umsatz je Monat gleich der Rechnung aus den Annahmen (gleiche Formel wie im Excel-Blatt)
plan26 = umsatz[(umsatz["jahr"] == 2026) & (umsatz["szenario"] == "Plan")]
saison = {m: wert("Saisonfaktor", m) for m in range(1, 13)}
summe_saison = sum(saison.values())
max_diff = 0.0
for m in range(1, 13):
    soll = 0.0
    for g in (1, 2, 3):
        menge = runden(wert("Jahresmenge_2025", g) * (1 + wert("Mengenwachstum")) *
                       saison[m] / summe_saison)
        preis = round(wert("Preis_2025", g) * (1 + wert("Preissteigerung")), 2)
        soll += menge * preis
    ist = plan26.loc[plan26["monat"] == m, "umsatz"].sum()
    max_diff = max(max_diff, abs(ist - soll))
pruefen("Plan-Umsatz je Monat gleich Rechnung aus Annahmen", max_diff < 1,
        f"größte Differenz {max_diff:,.2f} Euro")

# 5 Plan-Kosten je Monat gleich der Rechnung aus den Annahmen
kplan26 = kosten[(kosten["jahr"] == 2026) & (kosten["szenario"] == "Plan")]
max_diff = 0.0
ks_gruppe = {1: 100, 2: 110, 3: 120}
for m in range(1, 13):
    soll = 0.0
    for g in (1, 2, 3):
        menge = runden(wert("Jahresmenge_2025", g) * (1 + wert("Mengenwachstum")) *
                       saison[m] / summe_saison)
        mat = wert("Material_je_Stueck", g)
        alu = wert("Alu_Anteil", g)
        soll += runden(menge * mat * alu) + runden(menge * mat * (1 - alu))
        soll += runden(menge * wert("Energie_je_Stueck", g))
    for ks in (100, 110, 120, 200, 210, 220, 300, 310, 400, 410):
        soll += runden(wert("Mitarbeitende_Plan", ks) * wert("Personalkosten_2025", ks) *
                       (1 + wert("Tarif_2026")))
        soll += wert("Abschreibung", ks) + wert("Sonstiges", ks)
    soll += wert("Fremdinstandhaltung", 220)
    ist = kplan26.loc[kplan26["monat"] == m, "betrag"].sum()
    max_diff = max(max_diff, abs(ist - soll))
pruefen("Plan-Kosten je Monat gleich Rechnung aus Annahmen", max_diff < 1,
        f"größte Differenz {max_diff:,.2f} Euro")

# 6 Preis plus Volumen plus Mix gleich Gesamtabweichung (je Monat 2026, Plan gegen Ist)
max_diff = 0.0
for m in range(1, 11):
    p = umsatz[(umsatz["jahr"] == 2026) & (umsatz["monat"] == m) & (umsatz["szenario"] == "Plan")]
    i = umsatz[(umsatz["jahr"] == 2026) & (umsatz["monat"] == m) & (umsatz["szenario"] == "Ist")]
    pg = p.groupby("produktgruppe_id")[["menge", "umsatz"]].sum()
    ig = i.groupby("produktgruppe_id")[["menge", "umsatz"]].sum()
    pg["preis"] = pg["umsatz"] / pg["menge"]
    ig["preis"] = ig["umsatz"] / ig["menge"]
    q_plan, q_ist = pg["menge"].sum(), ig["menge"].sum()
    dp = pg["umsatz"].sum() / q_plan
    preis = ((ig["preis"] - pg["preis"]) * ig["menge"]).sum()
    volumen = (q_ist - q_plan) * dp
    mix = ((ig["menge"] / q_ist - pg["menge"] / q_plan) * q_ist * (pg["preis"] - dp)).sum()
    gesamt = ig["umsatz"].sum() - pg["umsatz"].sum()
    max_diff = max(max_diff, abs(preis + volumen + mix - gesamt))
pruefen("Preis plus Volumen plus Mix gleich Gesamtabweichung", max_diff < 1,
        f"größte Differenz {max_diff:,.4f} Euro")

# 7 Forecast nur für November und Dezember 2026
fc_monate = sorted(umsatz.loc[umsatz["szenario"] == "Forecast", "datum"].unique())
pruefen("Forecast nur November und Dezember 2026",
        fc_monate == ["2026-11-01", "2026-12-01"], ", ".join(fc_monate))

# 8 Annahmen im Excel-Modell gleich den Annahmen aus Python (nur wenn die Datei schon existiert)
if EXCEL.exists():
    from openpyxl import load_workbook
    wb = load_workbook(EXCEL, data_only=False)
    ws = wb["Annahmen"]
    excel_werte = {}
    for zeile in ws.iter_rows(min_row=1, values_only=True):
        if zeile and zeile[0] in set(annahmen["parameter"]):
            excel_werte[(zeile[0], "" if zeile[1] is None else str(zeile[1]))] = zeile[2]
    abweichend = [(p, s) for p, s, w in annahmen[["parameter", "schluessel", "wert"]]
                  .fillna("").itertuples(index=False)
                  if abs(float(excel_werte.get((p, str(s)), np.nan)) - float(w)) > 1e-9
                  or (p, str(s)) not in excel_werte]
    pruefen("Annahmen im Excel gleich Annahmen aus Python", not abweichend,
            f"{len(abweichend)} abweichende Werte")
else:
    ergebnisse.append(("Annahmen im Excel gleich Annahmen aus Python", "ÜBERSPRUNGEN",
                       "Excel-Datei noch nicht erstellt"))

zeilen = [f"{status:<12} {name} ({detail})" for name, status, detail in ergebnisse]
fehler = sum(1 for _, s, _ in ergebnisse if s == "FEHLER")
zeilen.append(f"Fehler: {fehler}")
text = "\n".join(zeilen)
print("Prüfungen der Rohdaten")
print(text)

from protokoll import abschnitt_schreiben  # noqa: E402

abschnitt_schreiben("Rohdaten", "python/02_pruefungen.py\n" + text)
