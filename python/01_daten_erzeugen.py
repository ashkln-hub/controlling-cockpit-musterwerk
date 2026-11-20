"""
Erzeugt alle Daten für das Controlling-Projekt der Musterwerk Leinetal GmbH (fiktiv).

Alle Werte sind erfunden. Das Skript nutzt einen festen Seed (42), damit bei
jedem Lauf genau dieselben Daten entstehen.

Ergebnis: CSV-Dateien in daten/roh/
"""

from pathlib import Path

import numpy as np
import pandas as pd

SEED = 42
rng = np.random.default_rng(SEED)

BASIS = Path(__file__).resolve().parent.parent
ZIEL = BASIS / "daten" / "roh"
ZIEL.mkdir(parents=True, exist_ok=True)


def runden(wert):
    """Kaufmännisch runden (0,5 wird aufgerundet), so wie RUNDEN in Excel."""
    return np.floor(np.asarray(wert, dtype=float) + 0.5 + 1e-9)


# ---------------------------------------------------------------------------
# Annahmen für den Plan (diese Werte stehen auch im Excel-Blatt Annahmen)
# ---------------------------------------------------------------------------

PRODUKTGRUPPEN = {1: "Präzisionsteile", 2: "Baugruppen", 3: "Ersatzteile"}

JAHRESMENGE_2025 = {1: 190_000, 2: 63_000, 3: 177_000}   # Stück pro Jahr
PREIS_2025 = {1: 100.0, 2: 250.0, 3: 50.0}               # Euro je Stück
MENGENWACHSTUM_2026 = 0.04
PREISSTEIGERUNG_2026 = 0.02

SAISON = {m: 1.0 for m in range(1, 13)}
SAISON[8] = 0.85
SAISON[12] = 0.80

MATERIAL_JE_STUECK_2026 = {1: 50.0, 2: 115.0, 3: 17.0}    # Euro je Stück
ALU_ANTEIL = {1: 0.70, 2: 0.30, 3: 0.10}                 # Anteil Aluminium am Material
ENERGIE_JE_STUECK_2026 = {1: 4.0, 2: 8.0, 3: 0.5}        # Euro je Stück
MATERIAL_FAKTOR_2025 = 0.97                              # Material 2025 war 3 % günstiger

TARIF_2026 = 0.03                                        # geplante Tarifsteigerung

KOSTENSTELLEN = [
    # id, Name, Bereich, Produktgruppe, Hilfskostenstelle
    (100, "Fertigung Präzisionsteile", "Fertigung", 1, 0),
    (110, "Fertigung Baugruppen", "Fertigung", 2, 0),
    (120, "Ersatzteillager und Versand", "Fertigung", 3, 0),
    (200, "Einkauf und Materialwirtschaft", "Material", None, 0),
    (210, "Qualitätssicherung", "Fertigung", None, 1),
    (220, "Instandhaltung", "Fertigung", None, 1),
    (300, "Vertrieb Inland", "Vertrieb", None, 0),
    (310, "Vertrieb Export", "Vertrieb", None, 0),
    (400, "Geschäftsführung und Verwaltung", "Verwaltung", None, 0),
    (410, "Finanzen und Controlling", "Verwaltung", None, 0),
]
KS_FUER_GRUPPE = {1: 100, 2: 110, 3: 120}

# Personalkosten je Mitarbeitendem und Monat 2025 in Euro
PERSONALKOSTEN_2025 = {100: 4600, 110: 4600, 120: 4600, 200: 5200, 210: 5000,
                       220: 4800, 300: 5600, 310: 5800, 400: 6500, 410: 5600}
# Geplante Anzahl Mitarbeitende 2026 und 2025
MA_PLAN_2026 = {100: 70, 110: 55, 120: 25, 200: 10, 210: 15,
                220: 15, 300: 15, 310: 12, 400: 18, 410: 10}
MA_PLAN_2025 = {**MA_PLAN_2026, 100: 68, 110: 54}

# Abschreibungen und sonstige Kosten je Monat in Euro (Plan 2026)
ABSCHREIBUNG = {100: 52000, 110: 38000, 120: 9000, 200: 2000, 210: 4000,
                220: 8000, 300: 1500, 310: 1500, 400: 12000, 410: 3000}
SONSTIGES = {100: 60000, 110: 50000, 120: 30000, 200: 12000, 210: 15000,
             220: 20000, 300: 45000, 310: 40000, 400: 50000, 410: 20000}
FREMDINSTANDHALTUNG_220 = 30000
SONSTIGES_FAKTOR_2025 = 0.98

# Szenariofaktoren für den Forecast (nur im Excel-Modell genutzt)
SZENARIEN = {"Basis": (1.00, 1.00), "Gut": (1.03, 0.98), "Schlecht": (0.95, 1.05)}

# Ereignisse 2026 (fiktiv)
E1_ALU = 0.12          # ab April: Aluminium 12 % teurer
E2_TARIF_IST = 0.06    # ab Mai: Tarif steigt um 6 % statt der geplanten 3 %
E3_KUNDE = "K01"       # August: Großkunde K01 verschiebt den Baugruppen-Auftrag ins Jahr 2027
E4_PREIS = 0.04        # ab Juli: Ersatzteile 4 % teurer
E5_ENERGIE = -0.10     # ab März: Energie 10 % günstiger
E6_REPARATUR = 350000  # Juni: ungeplante Reparatur in der Instandhaltung

# Konten
KONTEN = [
    (4000, "Umsatzerlöse", "Umsatz", None),
    (5000, "Material Aluminium", "Material", "variabel"),
    (5010, "Material Kunststoff und Zukaufteile", "Material", "variabel"),
    (5100, "Energie Fertigung", "Energie", "variabel"),
    (6000, "Löhne und Gehälter", "Personal", "fix"),
    (7000, "Abschreibungen", "Abschreibung", "fix"),
    (7100, "Fremdinstandhaltung", "Sonstiges", "fix"),
    (7200, "Sonstige betriebliche Kosten", "Sonstiges", "fix"),
]

MONATSNAMEN = ["Januar", "Februar", "März", "April", "Mai", "Juni", "Juli",
               "August", "September", "Oktober", "November", "Dezember"]


def datum(jahr, monat):
    return f"{jahr}-{monat:02d}-01"


# ---------------------------------------------------------------------------
# Dimensionen
# ---------------------------------------------------------------------------

dim_datum = pd.DataFrame([
    {"datum": datum(j, m), "jahr": j, "quartal": (m - 1) // 3 + 1, "monat": m,
     "monat_name": MONATSNAMEN[m - 1],
     "ist_abgeschlossen": int(j == 2025 or m <= 10)}
    for j in (2025, 2026) for m in range(1, 13)
])

dim_produktgruppe = pd.DataFrame(
    [{"produktgruppe_id": k, "produktgruppe": v} for k, v in PRODUKTGRUPPEN.items()])

REGIONEN = ["Niedersachsen", "übriges Deutschland", "EU", "Nicht-EU"]
kunden = []
for i in range(1, 21):
    if i == 1:
        region = "Niedersachsen"
    elif i == 2:
        region = "übriges Deutschland"
    elif i == 3:
        region = "EU"
    else:
        region = REGIONEN[(i - 4) % 4]
    kunden.append({"kunde_id": f"K{i:02d}", "kunde": f"Kunde {i:02d} (fiktiv)",
                   "region": region, "ist_grosskunde": int(i <= 3)})
dim_kunde = pd.DataFrame(kunden)
KUNDEN_IDS = list(dim_kunde["kunde_id"])

dim_kostenstelle = pd.DataFrame([
    {"kostenstelle_id": k, "kostenstelle": n, "bereich": b,
     "produktgruppe_id": pg, "ist_hilfskostenstelle": h}
    for k, n, b, pg, h in KOSTENSTELLEN
])
dim_kostenstelle["produktgruppe_id"] = dim_kostenstelle["produktgruppe_id"].astype("Int64")

dim_konto = pd.DataFrame([
    {"konto_id": k, "konto": n, "kontogruppe": g, "variabel_oder_fix": v}
    for k, n, g, v in KONTEN
])

# ---------------------------------------------------------------------------
# Kundenanteile je Produktgruppe (die drei Großkunden zusammen rund 40 %)
# ---------------------------------------------------------------------------

GROSSKUNDEN_ANTEIL = {1: [0.14, 0.12, 0.11], 2: [0.22, 0.12, 0.10], 3: [0.14, 0.12, 0.10]}
ANTEILE = {}
for g in PRODUKTGRUPPEN:
    rest = 1 - sum(GROSSKUNDEN_ANTEIL[g])
    gewichte = rng.uniform(0.5, 1.5, size=17)
    gewichte = gewichte / gewichte.sum() * rest
    ANTEILE[g] = np.concatenate([GROSSKUNDEN_ANTEIL[g], gewichte])


def verteilen(gesamt, anteile):
    """Verteilt eine ganze Zahl so auf Kunden, dass die Summe genau stimmt."""
    roh = gesamt * anteile
    ganz = np.floor(roh).astype(int)
    rest = int(gesamt - ganz.sum())
    reihenfolge = np.argsort(-(roh - ganz), kind="stable")
    ganz[reihenfolge[:rest]] += 1
    return ganz


def planmenge(jahr, g, m):
    """Plan-Menge je Produktgruppe und Monat. Gleiche Formel wie im Excel-Blatt Plan 2026."""
    faktor = 1 + MENGENWACHSTUM_2026 if jahr == 2026 else 1.0
    return int(runden(JAHRESMENGE_2025[g] * faktor * SAISON[m] / sum(SAISON.values())))


def planpreis(jahr, g):
    if jahr == 2026:
        return float(np.round(PREIS_2025[g] * (1 + PREISSTEIGERUNG_2026), 2))
    return PREIS_2025[g]


# ---------------------------------------------------------------------------
# Umsatz: Plan 2025, Plan 2026, Ist 2025, Ist 2026 (Januar bis Oktober)
# ---------------------------------------------------------------------------

umsatz_zeilen = []
plan_menge_kunde = {}

for jahr in (2025, 2026):
    for m in range(1, 13):
        for g in PRODUKTGRUPPEN:
            mengen = verteilen(planmenge(jahr, g, m), ANTEILE[g])
            preis = planpreis(jahr, g)
            for kid, menge in zip(KUNDEN_IDS, mengen):
                plan_menge_kunde[(jahr, m, g, kid)] = int(menge)
                umsatz_zeilen.append([datum(jahr, m), kid, g, "Plan", int(menge),
                                      preis, int(runden(menge * preis))])

ist_menge = {}
ist_preis = {}
for jahr in (2025, 2026):
    letzter_monat = 12 if jahr == 2025 else 10
    for m in range(1, letzter_monat + 1):
        for g in PRODUKTGRUPPEN:
            for kid in KUNDEN_IDS:
                basis = plan_menge_kunde[(jahr, m, g, kid)]
                menge = int(runden(max(basis * (1 + rng.normal(0, 0.03)), 0)))
                preis = planpreis(jahr, g)
                if jahr == 2026:
                    # E3: Großkunde verschiebt den Baugruppen-Auftrag im August komplett
                    if m == 8 and g == 2 and kid == E3_KUNDE:
                        menge = 0
                    # E4: Preiserhöhung bei Ersatzteilen ab Juli
                    if g == 3 and m >= 7:
                        preis = float(np.round(preis * (1 + E4_PREIS), 2))
                ist_menge[(jahr, m, g, kid)] = menge
                ist_preis[(jahr, m, g)] = preis
                umsatz_zeilen.append([datum(jahr, m), kid, g, "Ist", menge, preis,
                                      int(runden(menge * preis))])

# Forecast November und Dezember 2026:
# Mittel der letzten drei Ist-Monate (saisonbereinigt) mal Saisonfaktor.
# E3 ist einmalig. Für K01 Baugruppen zählen deshalb nur September und Oktober.
for m in (11, 12):
    for g in PRODUKTGRUPPEN:
        preis = ist_preis[(2026, 10, g)]  # E4 läuft weiter
        for kid in KUNDEN_IDS:
            monate = [9, 10] if (g == 2 and kid == E3_KUNDE) else [8, 9, 10]
            bereinigt = np.mean([ist_menge[(2026, x, g, kid)] / SAISON[x] for x in monate])
            menge = int(runden(bereinigt * SAISON[m]))
            ist_menge[(2026, m, g, kid)] = menge
            umsatz_zeilen.append([datum(2026, m), kid, g, "Forecast", menge, preis,
                                  int(runden(menge * preis))])

fakt_umsatz = pd.DataFrame(umsatz_zeilen, columns=[
    "datum", "kunde_id", "produktgruppe_id", "szenario", "menge", "preis", "umsatz"])


def menge_gruppe(jahr, m, g, quelle):
    return sum(quelle[(jahr, m, g, k)] for k in KUNDEN_IDS)


# ---------------------------------------------------------------------------
# Personal: Plan, Ist, Forecast
# ---------------------------------------------------------------------------

personal_zeilen = []
ma = {}
for jahr in (2025, 2026):
    plan_ma = MA_PLAN_2026 if jahr == 2026 else MA_PLAN_2025
    for m in range(1, 13):
        for ks in plan_ma:
            ma[(jahr, m, ks, "Plan")] = plan_ma[ks]
            personal_zeilen.append([datum(jahr, m), ks, "Plan", plan_ma[ks]])
    letzter_monat = 12 if jahr == 2025 else 10
    for m in range(1, letzter_monat + 1):
        for ks in plan_ma:
            anzahl = int(plan_ma[ks] + rng.integers(-1, 2))
            ma[(jahr, m, ks, "Ist")] = anzahl
            personal_zeilen.append([datum(jahr, m), ks, "Ist", anzahl])
for m in (11, 12):
    for ks in MA_PLAN_2026:
        anzahl = ma[(2026, 10, ks, "Ist")]
        ma[(2026, m, ks, "Forecast")] = anzahl
        personal_zeilen.append([datum(2026, m), ks, "Forecast", anzahl])

fakt_personal = pd.DataFrame(personal_zeilen, columns=[
    "datum", "kostenstelle_id", "szenario", "anzahl_mitarbeitende"])

# ---------------------------------------------------------------------------
# Kosten: Plan, Ist, Forecast
# ---------------------------------------------------------------------------


def stueckkosten(jahr, g):
    faktor = 1.0 if jahr == 2026 else MATERIAL_FAKTOR_2025
    return MATERIAL_JE_STUECK_2026[g] * faktor, ENERGIE_JE_STUECK_2026[g]


def personalkosten_je_ma(jahr, ks):
    if jahr == 2026:
        return PERSONALKOSTEN_2025[ks] * (1 + TARIF_2026)
    return PERSONALKOSTEN_2025[ks]


def kosten_monat(jahr, m, szenario, mengen):
    """Liefert alle Kostenzeilen eines Monats. mengen ist ein Dict je Produktgruppe."""
    zeilen = []
    ist = szenario in ("Ist", "Forecast")
    sonst_faktor = 1.0 if jahr == 2026 else SONSTIGES_FAKTOR_2025

    # Variable Kosten nur auf den Fertigungskostenstellen 100, 110, 120
    for g, ks in KS_FUER_GRUPPE.items():
        mat, ene = stueckkosten(jahr, g)
        alu = mengen[g] * mat * ALU_ANTEIL[g]
        kunst = mengen[g] * mat * (1 - ALU_ANTEIL[g])
        energie = mengen[g] * ene
        if ist and jahr == 2026:
            if m >= 4:
                alu = alu * (1 + E1_ALU)           # E1
            if m >= 3:
                energie = energie * (1 + E5_ENERGIE)  # E5
        if szenario == "Ist":
            alu = alu * (1 + rng.normal(0, 0.01))
            kunst = kunst * (1 + rng.normal(0, 0.01))
            energie = energie * (1 + rng.normal(0, 0.01))
        zeilen += [[ks, 5000, alu], [ks, 5010, kunst], [ks, 5100, energie]]

    # Fixe Kosten auf allen Kostenstellen
    for ks in PERSONALKOSTEN_2025:
        anzahl = ma[(jahr, m, ks, szenario)]
        personal = anzahl * personalkosten_je_ma(jahr, ks)
        if ist and jahr == 2026 and m >= 5:
            personal = personal * (1 + E2_TARIF_IST) / (1 + TARIF_2026)  # E2
        if szenario == "Ist":
            personal = personal * (1 + rng.normal(0, 0.005))
        abschreibung = ABSCHREIBUNG[ks]
        sonstiges = SONSTIGES[ks] * sonst_faktor
        if szenario == "Ist":
            sonstiges = sonstiges * (1 + rng.normal(0, 0.03))
        zeilen += [[ks, 6000, personal], [ks, 7000, abschreibung], [ks, 7200, sonstiges]]
        if ks == 220:
            fremd = FREMDINSTANDHALTUNG_220 * sonst_faktor
            if szenario == "Ist":
                fremd = fremd * (1 + rng.normal(0, 0.03))
                if jahr == 2026 and m == 6:
                    fremd = fremd + E6_REPARATUR  # E6
            zeilen.append([ks, 7100, fremd])
    return [[datum(jahr, m), ks, konto, szenario, int(runden(betrag))]
            for ks, konto, betrag in zeilen]


kosten_zeilen = []
for jahr in (2025, 2026):
    for m in range(1, 13):
        mengen = {g: planmenge(jahr, g, m) for g in PRODUKTGRUPPEN}
        kosten_zeilen += kosten_monat(jahr, m, "Plan", mengen)
    letzter_monat = 12 if jahr == 2025 else 10
    for m in range(1, letzter_monat + 1):
        mengen = {g: menge_gruppe(jahr, m, g, ist_menge) for g in PRODUKTGRUPPEN}
        kosten_zeilen += kosten_monat(jahr, m, "Ist", mengen)

fakt_kosten = pd.DataFrame(kosten_zeilen, columns=[
    "datum", "kostenstelle_id", "konto_id", "szenario", "betrag"])

# Forecast der Kosten: variable Kosten aus Forecast-Menge, E1, E2, E5 laufen weiter.
# Sonstige Kosten als Mittel der letzten drei Ist-Monate, die Reparatur E6 fällt weg.
ist_2026 = fakt_kosten[(fakt_kosten["szenario"] == "Ist") &
                       (fakt_kosten["datum"].isin([datum(2026, x) for x in (8, 9, 10)]))]
mittel_sonst = ist_2026.groupby(["kostenstelle_id", "konto_id"])["betrag"].mean()

fc_zeilen = []
for m in (11, 12):
    mengen = {g: menge_gruppe(2026, m, g, ist_menge) for g in PRODUKTGRUPPEN}
    for zeile in kosten_monat(2026, m, "Forecast", mengen):
        _, ks, konto, _, betrag = zeile
        if konto in (7100, 7200):
            zeile[4] = int(runden(mittel_sonst[(ks, konto)]))
        fc_zeilen.append(zeile)
fakt_kosten = pd.concat([fakt_kosten, pd.DataFrame(fc_zeilen, columns=fakt_kosten.columns)],
                        ignore_index=True)

# ---------------------------------------------------------------------------
# Annahmen als CSV (Grundlage für das Excel-Blatt Annahmen)
# ---------------------------------------------------------------------------

annahmen = []
for g, name in PRODUKTGRUPPEN.items():
    annahmen += [
        ["Jahresmenge_2025", g, JAHRESMENGE_2025[g], "Stück", f"Plan-Menge 2025 {name}"],
        ["Preis_2025", g, PREIS_2025[g], "Euro je Stück", f"Plan-Preis 2025 {name}"],
        ["Material_je_Stueck", g, MATERIAL_JE_STUECK_2026[g], "Euro je Stück",
         f"Plan-Materialkosten 2026 {name}"],
        ["Alu_Anteil", g, ALU_ANTEIL[g], "Anteil", f"Anteil Aluminium am Material {name}"],
        ["Energie_je_Stueck", g, ENERGIE_JE_STUECK_2026[g], "Euro je Stück",
         f"Plan-Energiekosten 2026 {name}"],
    ]
annahmen += [
    ["Mengenwachstum", "", MENGENWACHSTUM_2026, "Anteil", "Mengenwachstum Plan 2026 gegen 2025"],
    ["Preissteigerung", "", PREISSTEIGERUNG_2026, "Anteil", "Preissteigerung Plan 2026 gegen 2025"],
    ["Tarif_2026", "", TARIF_2026, "Anteil", "Geplante Tarifsteigerung 2026"],
    ["Alu_Aufschlag", "", E1_ALU, "Anteil", "Aufschlag Aluminium seit April 2026 (Ist)"],
]
for m in range(1, 13):
    annahmen.append(["Saisonfaktor", m, SAISON[m], "Faktor", MONATSNAMEN[m - 1]])
for ks, *_ in KOSTENSTELLEN:
    annahmen += [
        ["Mitarbeitende_Plan", ks, MA_PLAN_2026[ks], "Anzahl", f"Plan-Mitarbeitende Kostenstelle {ks}"],
        ["Personalkosten_2025", ks, PERSONALKOSTEN_2025[ks], "Euro je MA und Monat",
         f"Personalkosten 2025 Kostenstelle {ks}"],
        ["Abschreibung", ks, ABSCHREIBUNG[ks], "Euro je Monat", f"Abschreibung Kostenstelle {ks}"],
        ["Sonstiges", ks, SONSTIGES[ks], "Euro je Monat", f"Sonstige Kosten Kostenstelle {ks}"],
    ]
annahmen.append(["Fremdinstandhaltung", 220, FREMDINSTANDHALTUNG_220, "Euro je Monat",
                 "Fremdinstandhaltung Kostenstelle 220"])
for name, (uf, mf) in SZENARIEN.items():
    annahmen += [["Szenario_Umsatz", name, uf, "Faktor", f"Umsatzfaktor Szenario {name}"],
                 ["Szenario_Material", name, mf, "Faktor", f"Materialfaktor Szenario {name}"]]
annahmen_df = pd.DataFrame(annahmen, columns=["parameter", "schluessel", "wert", "einheit",
                                              "beschreibung"])

# ---------------------------------------------------------------------------
# Export
# ---------------------------------------------------------------------------

dateien = {
    "dim_datum.csv": dim_datum,
    "dim_produktgruppe.csv": dim_produktgruppe,
    "dim_kunde.csv": dim_kunde,
    "dim_kostenstelle.csv": dim_kostenstelle,
    "dim_konto.csv": dim_konto,
    "fakt_umsatz.csv": fakt_umsatz,
    "fakt_kosten.csv": fakt_kosten,
    "fakt_personal.csv": fakt_personal,
    "annahmen_plan_2026.csv": annahmen_df,
}
for name, df in dateien.items():
    df.to_csv(ZIEL / name, index=False, encoding="utf-8")
    print(f"{name}: {len(df)} Zeilen")
