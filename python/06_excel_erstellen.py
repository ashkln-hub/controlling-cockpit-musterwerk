"""
Erstellt das Excel-Modell excel/Controlling_Modell_Musterwerk.xlsx für die
Musterwerk Leinetal GmbH (fiktiv).

Regeln im Modell:
  Eingaben stehen nur im Blatt Annahmen (blaue Schrift, hellgelber Hintergrund).
  Plan 2026 rechnet nur mit Formeln aus den Annahmen.
  Ist 2026 enthält feste Werte aus den CSV-Dateien.
  Alle Auswertungsblätter greifen per SUMMEWENNS und INDEX auf Plan und Ist zu.
  Kontrollzellen zeigen OK oder Fehler (Toleranz 1 Euro).
"""

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as spalte
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

BASIS = Path(__file__).resolve().parent.parent
ROH = BASIS / "daten" / "roh"
ZIEL = BASIS / "excel" / "Controlling_Modell_Musterwerk.xlsx"
ZIEL.parent.mkdir(exist_ok=True)

# ---------------------------------------------------------------------------
# Daten laden
# ---------------------------------------------------------------------------

annahmen = pd.read_csv(ROH / "annahmen_plan_2026.csv", dtype={"schluessel": str})
annahmen["schluessel"] = annahmen["schluessel"].fillna("")
umsatz = pd.read_csv(ROH / "fakt_umsatz.csv")
kosten = pd.read_csv(ROH / "fakt_kosten.csv")
personal = pd.read_csv(ROH / "fakt_personal.csv")
konten = pd.read_csv(ROH / "dim_konto.csv")
kst = pd.read_csv(ROH / "dim_kostenstelle.csv")
pgs = pd.read_csv(ROH / "dim_produktgruppe.csv")

PG_NAME = dict(zip(pgs["produktgruppe_id"], pgs["produktgruppe"]))
KS_NAME = dict(zip(kst["kostenstelle_id"], kst["kostenstelle"]))
KONTO_NAME = dict(zip(konten["konto_id"], konten["konto"]))
KONTO_GRUPPE = dict(zip(konten["konto_id"], konten["kontogruppe"]))
KONTO_ART = dict(zip(konten["konto_id"], konten["variabel_oder_fix"].fillna("")))
KS_LISTE = list(kst["kostenstelle_id"])
KS_PG = {100: 1, 110: 2, 120: 3}
PG_KS = {v: k for k, v in KS_PG.items()}
HILFS = [210, 220]
MONATE = ["Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August",
          "September", "Oktober", "November", "Dezember"]

# ---------------------------------------------------------------------------
# Formate
# ---------------------------------------------------------------------------

BLAU = Font(color="0000FF")
FETT = Font(bold=True)
TITEL = Font(bold=True, size=14, color="1F3864")
UNTERTITEL = Font(bold=True, size=11, color="1F3864")
KOPF_FUELLUNG = PatternFill("solid", fgColor="D9E1F2")
EINGABE_FUELLUNG = PatternFill("solid", fgColor="FFFFCC")
SUMME_FUELLUNG = PatternFill("solid", fgColor="F2F2F2")
KONTROLLE_FUELLUNG = PatternFill("solid", fgColor="E2EFDA")
DUENN = Side(style="thin", color="BFBFBF")
RAHMEN = Border(top=DUENN, bottom=DUENN, left=DUENN, right=DUENN)
EURO = "#,##0"
EURO2 = "#,##0.00"
PROZENT = "0.0%"

wb = Workbook()
kontrollen = []  # (Beschreibung, Blatt, Zelle)


def name_anlegen(name, blatt, bereich):
    wb.defined_names[name] = DefinedName(name, attr_text=f"'{blatt}'!{bereich}")


def kopf(ws, zeile, werte, start=1):
    for i, w in enumerate(werte):
        c = ws.cell(zeile, start + i, w)
        c.font = FETT
        c.fill = KOPF_FUELLUNG
        c.border = RAHMEN
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def kontrollzelle(ws, zeile, spalte_nr, ausdruck, beschreibung):
    c = ws.cell(zeile, spalte_nr, f'=IF(ABS({ausdruck})<1,"OK","Fehler")')
    c.font = FETT
    c.fill = KONTROLLE_FUELLUNG
    c.alignment = Alignment(horizontal="center")
    kontrollen.append((beschreibung, ws.title, f"{spalte(spalte_nr)}{zeile}"))
    return c


def breiten(ws, werte):
    for buchstabe, breite in werte.items():
        ws.column_dimensions[buchstabe].width = breite


def format_bereich(ws, zeile1, zeile2, spalte1, spalte2, zahlformat):
    for r in range(zeile1, zeile2 + 1):
        for c in range(spalte1, spalte2 + 1):
            ws.cell(r, c).number_format = zahlformat


# ---------------------------------------------------------------------------
# Blatt Deckblatt (Inhalt wird am Ende gefüllt, wenn alle Kontrollen bekannt sind)
# ---------------------------------------------------------------------------

ws_deck = wb.active
ws_deck.title = "Deckblatt"

# ---------------------------------------------------------------------------
# Blatt Annahmen
# ---------------------------------------------------------------------------

ws_a = wb.create_sheet("Annahmen")
ws_a["A1"] = "Annahmen Plan 2026"
ws_a["A1"].font = TITEL
ws_a["A2"] = ("Alle Eingaben stehen auf diesem Blatt: blaue Schrift auf hellgelbem Grund. "
              "Alle anderen Blätter rechnen mit Formeln. Alle Werte sind fiktiv.")
kopf(ws_a, 4, ["Parameter", "Schlüssel", "Wert", "Einheit", "Beschreibung", "Name im Modell"])

BLOECKE = [
    ("Produktgruppen (Schlüssel = Produktgruppe 1, 2, 3)", [
        ("Jahresmenge_2025", "Jahresmenge_2025"),
        ("Preis_2025", "Preis_2025"),
        ("Material_je_Stueck", "Material_je_Stueck"),
        ("Alu_Anteil", "Alu_Anteil"),
        ("Energie_je_Stueck", "Energie_je_Stueck"),
    ]),
    ("Allgemeine Annahmen", [
        ("Mengenwachstum", "Mengenwachstum"),
        ("Preissteigerung", "Preissteigerung"),
        ("Tarif_2026", "Tarif_2026"),
        ("Alu_Aufschlag", "Alu_Aufschlag"),
    ]),
    ("Saisonfaktoren (Schlüssel = Monat)", [("Saisonfaktor", "Saison")]),
    ("Kostenstellen (Schlüssel = Kostenstelle)", [
        ("Mitarbeitende_Plan", "MA_Plan"),
        ("Personalkosten_2025", "Personalkosten_2025"),
        ("Abschreibung", "Abschreibung_Plan"),
        ("Sonstiges", "Sonstiges_Plan"),
        ("Fremdinstandhaltung", "Fremdinstandhaltung"),
    ]),
    ("Szenariofaktoren für den Forecast (Schlüssel = Szenario)", [
        ("Szenario_Umsatz", "Faktor_Umsatz"),
        ("Szenario_Material", "Faktor_Material"),
    ]),
]

zeile = 5
for titel, parameter_liste in BLOECKE:
    zeile += 1
    ws_a.cell(zeile, 1, titel).font = UNTERTITEL
    zeile += 1
    for parameter, modellname in parameter_liste:
        teil = annahmen[annahmen["parameter"] == parameter]
        start = zeile
        for _, z in teil.iterrows():
            schluessel = z["schluessel"]
            if schluessel.isdigit():
                schluessel = int(schluessel)
            ws_a.cell(zeile, 1, parameter)
            ws_a.cell(zeile, 2, schluessel if schluessel != "" else None)
            c = ws_a.cell(zeile, 3, float(z["wert"]))
            c.font = BLAU
            c.fill = EINGABE_FUELLUNG
            c.border = RAHMEN
            if z["einheit"] == "Anteil":
                c.number_format = "0.0%"
            elif "Euro" in z["einheit"] and float(z["wert"]) >= 100:
                c.number_format = EURO
            ws_a.cell(zeile, 4, z["einheit"])
            ws_a.cell(zeile, 5, z["beschreibung"])
            ws_a.cell(zeile, 6, modellname)
            zeile += 1
        name_anlegen(modellname, "Annahmen", f"$C${start}:$C${zeile - 1}")
        if parameter == "Mitarbeitende_Plan":
            name_anlegen("KS_Liste", "Annahmen", f"$B${start}:$B${zeile - 1}")
        if parameter == "Szenario_Umsatz":
            name_anlegen("Szenarien", "Annahmen", f"$B${start}:$B${zeile - 1}")

zeile += 1
ws_a.cell(zeile, 1, "Stammdaten für Formeln").font = UNTERTITEL
zeile += 1
ws_a.cell(zeile, 1, "Konto_Aluminium")
c = ws_a.cell(zeile, 3, 5000)
c.font = BLAU
c.fill = EINGABE_FUELLUNG
c.border = RAHMEN
ws_a.cell(zeile, 4, "Kontonummer")
ws_a.cell(zeile, 5, "Konto für Aluminium, genutzt im Blatt Forecast")
ws_a.cell(zeile, 6, "Konto_Aluminium")
name_anlegen("Konto_Aluminium", "Annahmen", f"$C${zeile}")
breiten(ws_a, {"A": 22, "B": 11, "C": 13, "D": 22, "E": 46, "F": 22})
ws_a.freeze_panes = "A5"

# ---------------------------------------------------------------------------
# Blatt Plan 2026
# ---------------------------------------------------------------------------

ws_p = wb.create_sheet("Plan 2026")
ws_p["A1"] = "Plan 2026 (Budget) nach Monat, Produktgruppe und Kostenstelle"
ws_p["A1"].font = TITEL
ws_p["A2"] = "Nur Formeln. Alle Eingaben kommen aus dem Blatt Annahmen."
M1 = 7  # Spalte G = Januar
for m in range(1, 13):
    ws_p.cell(3, M1 + m - 1, MONATE[m - 1]).font = FETT
kopf(ws_p, 4, ["PG", "Produktgruppe", "Größe", "", "", ""] + list(range(1, 13)) + ["Summe 2026"])

P_MENGE, P_UMSATZ = {}, {}
zeile = 5
for g in (1, 2, 3):
    P_MENGE[g] = zeile
    P_UMSATZ[g] = zeile + 2
    for i, groesse in enumerate(["Menge", "Preis", "Umsatz"]):
        r = zeile + i
        ws_p.cell(r, 1, g)
        ws_p.cell(r, 2, PG_NAME[g])
        ws_p.cell(r, 3, groesse)
        for m in range(1, 13):
            col = spalte(M1 + m - 1)
            if groesse == "Menge":
                f = (f"=ROUND(INDEX(Jahresmenge_2025,$A{r})*(1+Mengenwachstum)"
                     f"*INDEX(Saison,{col}$4)/SUM(Saison),0)")
                fmt = EURO
            elif groesse == "Preis":
                f = f"=ROUND(INDEX(Preis_2025,$A{r})*(1+Preissteigerung),2)"
                fmt = EURO2
            else:
                f = f"={col}{zeile}*{col}{zeile + 1}"
                fmt = EURO
            c = ws_p.cell(r, M1 + m - 1, f)
            c.number_format = fmt
        if groesse != "Preis":
            c = ws_p.cell(r, 19, f"=SUM(G{r}:R{r})")
            c.number_format = EURO
    zeile += 3
P_UMSATZ_GES = zeile
ws_p.cell(zeile, 2, "Umsatz gesamt").font = FETT
P_MENGE_GES = zeile + 1
ws_p.cell(zeile + 1, 2, "Menge gesamt").font = FETT
for m in range(1, 14):
    col = spalte(M1 + m - 1)
    c = ws_p.cell(zeile, M1 + m - 1, "=" + "+".join(f"{col}{P_UMSATZ[g]}" for g in (1, 2, 3)))
    c.number_format = EURO
    c.font = FETT
    c.fill = SUMME_FUELLUNG
    c = ws_p.cell(zeile + 1, M1 + m - 1, "=" + "+".join(f"{col}{P_MENGE[g]}" for g in (1, 2, 3)))
    c.number_format = EURO
P_U_ERSTE, P_U_LETZTE = 5, P_UMSATZ[3]

# Kostenblock
KOMBIS = []
for ks in KS_LISTE:
    if ks in KS_PG:
        konten_ks = [5000, 5010, 5100, 6000, 7000, 7200]
    elif ks == 220:
        konten_ks = [6000, 7000, 7100, 7200]
    else:
        konten_ks = [6000, 7000, 7200]
    KOMBIS += [(ks, k) for k in konten_ks]

zeile = P_MENGE_GES + 2
ws_p.cell(zeile, 1, "Kosten nach Kostenstelle und Konto").font = UNTERTITEL
zeile += 1
kopf(ws_p, zeile, ["KS", "Konto", "PG", "Kontogruppe", "Art", "Bezeichnung"]
     + list(range(1, 13)) + ["Summe 2026"])
P_K_KOPF = zeile
P_K_ERSTE = zeile + 1
P_K_LETZTE = P_K_ERSTE + len(KOMBIS) - 1
P_MA_ERSTE = P_K_LETZTE + 6
ma_zeile = {ks: P_MA_ERSTE + i for i, ks in enumerate(KS_LISTE)}

for i, (ks, konto) in enumerate(KOMBIS):
    r = P_K_ERSTE + i
    pg = KS_PG.get(ks)
    ws_p.cell(r, 1, ks)
    ws_p.cell(r, 2, konto)
    ws_p.cell(r, 3, pg)
    ws_p.cell(r, 4, KONTO_GRUPPE[konto])
    ws_p.cell(r, 5, KONTO_ART[konto])
    ws_p.cell(r, 6, f"{KS_NAME[ks]}: {KONTO_NAME[konto]}")
    for m in range(1, 13):
        col = spalte(M1 + m - 1)
        pos = f"MATCH($A{r},KS_Liste,0)"
        if konto == 5000:
            f = f"=ROUND({col}${P_MENGE[pg]}*INDEX(Material_je_Stueck,$C{r})*INDEX(Alu_Anteil,$C{r}),0)"
        elif konto == 5010:
            f = (f"=ROUND({col}${P_MENGE[pg]}*INDEX(Material_je_Stueck,$C{r})"
                 f"*(1-INDEX(Alu_Anteil,$C{r})),0)")
        elif konto == 5100:
            f = f"=ROUND({col}${P_MENGE[pg]}*INDEX(Energie_je_Stueck,$C{r}),0)"
        elif konto == 6000:
            f = f"=ROUND({col}{ma_zeile[ks]}*INDEX(Personalkosten_2025,{pos})*(1+Tarif_2026),0)"
        elif konto == 7000:
            f = f"=INDEX(Abschreibung_Plan,{pos})"
        elif konto == 7100:
            f = "=Fremdinstandhaltung"
        else:
            f = f"=INDEX(Sonstiges_Plan,{pos})"
        ws_p.cell(r, M1 + m - 1, f).number_format = EURO
    ws_p.cell(r, 19, f"=SUM(G{r}:R{r})").number_format = EURO

P_K_GES = P_K_LETZTE + 1
P_EBIT = P_K_LETZTE + 2
P_EBIT_MARGE = P_K_LETZTE + 3
ws_p.cell(P_K_GES, 6, "Kosten gesamt").font = FETT
ws_p.cell(P_EBIT, 6, "EBIT Plan").font = FETT
ws_p.cell(P_EBIT_MARGE, 6, "EBIT-Marge Plan").font = FETT
for m in range(1, 14):
    col = spalte(M1 + m - 1)
    c = ws_p.cell(P_K_GES, M1 + m - 1, f"=SUM({col}{P_K_ERSTE}:{col}{P_K_LETZTE})")
    c.number_format = EURO
    c.fill = SUMME_FUELLUNG
    c = ws_p.cell(P_EBIT, M1 + m - 1, f"={col}{P_UMSATZ_GES}-{col}{P_K_GES}")
    c.number_format = EURO
    c.font = FETT
    c.fill = SUMME_FUELLUNG
    ws_p.cell(P_EBIT_MARGE, M1 + m - 1, f"={col}{P_EBIT}/{col}{P_UMSATZ_GES}").number_format = PROZENT

ws_p.cell(P_MA_ERSTE - 2, 1, "Mitarbeitende Plan je Kostenstelle").font = UNTERTITEL
kopf(ws_p, P_MA_ERSTE - 1, ["KS", "", "", "", "", "Kostenstelle"] + list(range(1, 13)) + ["Durchschnitt"])
for ks in KS_LISTE:
    r = ma_zeile[ks]
    ws_p.cell(r, 1, ks)
    ws_p.cell(r, 6, KS_NAME[ks])
    for m in range(1, 13):
        ws_p.cell(r, M1 + m - 1, f"=INDEX(MA_Plan,MATCH($A{r},KS_Liste,0))")
    ws_p.cell(r, 19, f"=AVERAGE(G{r}:R{r})").number_format = "0.0"
P_MA_LETZTE = ma_zeile[KS_LISTE[-1]]
P_MA_GES = P_MA_LETZTE + 1
ws_p.cell(P_MA_GES, 6, "Mitarbeitende gesamt").font = FETT
for m in range(1, 14):
    col = spalte(M1 + m - 1)
    ws_p.cell(P_MA_GES, M1 + m - 1, f"=SUM({col}{P_MA_ERSTE}:{col}{P_MA_LETZTE})").font = FETT

r = P_MA_GES + 2
ws_p.cell(r, 6, "Kontrolle: Jahresumsatz gleich Summe der Produktgruppen")
kontrollzelle(ws_p, r, 7,
              f"S{P_UMSATZ_GES}-SUM(G{P_UMSATZ[1]}:R{P_UMSATZ[1]})-SUM(G{P_UMSATZ[2]}:R{P_UMSATZ[2]})"
              f"-SUM(G{P_UMSATZ[3]}:R{P_UMSATZ[3]})",
              "Plan 2026: Jahresumsatz gleich Summe der Produktgruppen")
r += 1
ws_p.cell(r, 6, "Kontrolle: Kosten gesamt gleich Summe variabel plus fix")
kontrollzelle(ws_p, r, 7,
              f'S{P_K_GES}-SUMIFS(S{P_K_ERSTE}:S{P_K_LETZTE},E{P_K_ERSTE}:E{P_K_LETZTE},"variabel")'
              f'-SUMIFS(S{P_K_ERSTE}:S{P_K_LETZTE},E{P_K_ERSTE}:E{P_K_LETZTE},"fix")',
              "Plan 2026: Kosten gesamt gleich variabel plus fix")
breiten(ws_p, {"A": 6, "B": 16, "C": 8, "D": 13, "E": 9, "F": 52, "S": 14})
for m in range(12):
    ws_p.column_dimensions[spalte(M1 + m)].width = 12
ws_p.freeze_panes = "G5"

# Bereiche im Plan, die andere Blätter nutzen
PU_WERTE = f"'Plan 2026'!$G${P_U_ERSTE}:$R${P_U_LETZTE}"
PU_PG = f"'Plan 2026'!$A${P_U_ERSTE}:$A${P_U_LETZTE}"
PU_GR = f"'Plan 2026'!$C${P_U_ERSTE}:$C${P_U_LETZTE}"
PK_WERTE = f"'Plan 2026'!$G${P_K_ERSTE}:$R${P_K_LETZTE}"
PK_KS = f"'Plan 2026'!$A${P_K_ERSTE}:$A${P_K_LETZTE}"
PK_GRUPPE = f"'Plan 2026'!$D${P_K_ERSTE}:$D${P_K_LETZTE}"
PK_ART = f"'Plan 2026'!$E${P_K_ERSTE}:$E${P_K_LETZTE}"
PMA_WERTE = f"'Plan 2026'!$G${P_MA_ERSTE}:$R${P_MA_LETZTE}"
PMA_KS = f"'Plan 2026'!$A${P_MA_ERSTE}:$A${P_MA_LETZTE}"

# ---------------------------------------------------------------------------
# Blatt Ist 2026 (feste Werte aus den CSV-Dateien)
# ---------------------------------------------------------------------------

ws_i = wb.create_sheet("Ist 2026")
ws_i["A1"] = "Ist 2026 (Januar bis Oktober) und Forecast (November und Dezember)"
ws_i["A1"].font = TITEL
ws_i["A2"] = ("Feste Werte aus daten/roh/. Ersetzen per Power Query: Daten, Aus Text/CSV "
              "(Anleitung im Deckblatt). Spalte szenario unterscheidet Ist und Forecast.")
ws_i["A4"] = "Umsatz"
ws_i["J4"] = "Kosten"
ws_i["S4"] = "Personal"
for zelle in ("A4", "J4", "S4"):
    ws_i[zelle].font = UNTERTITEL

u26 = umsatz[(umsatz["datum"].str[:4] == "2026") & (umsatz["szenario"] != "Plan")].copy()
k26 = kosten[(kosten["datum"].str[:4] == "2026") & (kosten["szenario"] != "Plan")].copy()
p26 = personal[(personal["datum"].str[:4] == "2026") & (personal["szenario"] != "Plan")].copy()
for df in (u26, k26, p26):
    df["monat"] = df["datum"].str[5:7].astype(int)
k26["kontogruppe"] = k26["konto_id"].map(KONTO_GRUPPE)
k26["art"] = k26["konto_id"].map(KONTO_ART)

TABELLEN = [
    (1, u26, ["datum", "monat", "kunde_id", "produktgruppe_id", "szenario", "menge", "preis", "umsatz"]),
    (10, k26, ["datum", "monat", "kostenstelle_id", "konto_id", "kontogruppe", "art", "szenario", "betrag"]),
    (19, p26, ["datum", "monat", "kostenstelle_id", "szenario", "anzahl_mitarbeitende"]),
]
I_ERSTE = 7
grenzen = {}
for start, df, spalten in TABELLEN:
    kopf(ws_i, 6, spalten, start=start)
    for i, z in enumerate(df[spalten].itertuples(index=False)):
        for j, wert in enumerate(z):
            c = ws_i.cell(I_ERSTE + i, start + j, wert.item() if hasattr(wert, "item") else wert)
            if spalten[j] in ("umsatz", "betrag", "menge"):
                c.number_format = EURO
            elif spalten[j] == "preis":
                c.number_format = EURO2
    grenzen[start] = I_ERSTE + len(df) - 1


def ist_name(name, start, offset):
    col = spalte(start + offset)
    name_anlegen(name, "Ist 2026", f"${col}${I_ERSTE}:${col}${grenzen[start]}")


for name, off in [("Ist_U_Monat", 1), ("Ist_U_PG", 3), ("Ist_U_Szen", 4), ("Ist_U_Menge", 5),
                  ("Ist_U_Umsatz", 7)]:
    ist_name(name, 1, off)
for name, off in [("Ist_K_Monat", 1), ("Ist_K_KS", 2), ("Ist_K_Konto", 3), ("Ist_K_Gruppe", 4),
                  ("Ist_K_Art", 5), ("Ist_K_Szen", 6), ("Ist_K_Betrag", 7)]:
    ist_name(name, 10, off)
for name, off in [("Ist_P_Monat", 1), ("Ist_P_KS", 2), ("Ist_P_Szen", 3), ("Ist_P_Anzahl", 4)]:
    ist_name(name, 19, off)
for col in range(1, 25):
    ws_i.column_dimensions[spalte(col)].width = 12
ws_i.column_dimensions["N"].width = 13
ws_i.freeze_panes = "A7"

IST_DA = 'COUNTIFS(Ist_U_Monat,$A{r},Ist_U_Szen,"Ist")>0'

# ---------------------------------------------------------------------------
# Blatt Soll-Ist
# ---------------------------------------------------------------------------

ws_s = wb.create_sheet("Soll-Ist")
ws_s["A1"] = "Soll-Ist-Vergleich Umsatz 2026 je Monat und kumuliert (YTD)"
ws_s["A1"].font = TITEL
ws_s["A2"] = "Abweichung = Ist minus Plan. Positive Werte sind besser als Plan."

zeile = 4
summen_ist = {}
for block in (1, 2, 3, "gesamt"):
    titelzeile = zeile
    if block == "gesamt":
        ws_s.cell(zeile, 1, "Gesamt").font = UNTERTITEL
    else:
        ws_s.cell(zeile, 1, "Produktgruppe").font = UNTERTITEL
        ws_s.cell(zeile, 2, block).font = UNTERTITEL
        ws_s.cell(zeile, 3, PG_NAME[block]).font = UNTERTITEL
    kopf(ws_s, zeile + 1, ["Monat", "Monatsname", "Plan", "Ist", "Abweichung", "Abweichung %",
                           "Plan YTD", "Ist YTD", "Abweichung YTD", "Abweichung YTD %"])
    erste = zeile + 2
    for m in range(1, 13):
        r = erste + m - 1
        ws_s.cell(r, 1, m)
        ws_s.cell(r, 2, MONATE[m - 1])
        if block == "gesamt":
            ws_s.cell(r, 3, f"=INDEX('Plan 2026'!$G${P_UMSATZ_GES}:$R${P_UMSATZ_GES},1,$A{r})")
            ist = f'SUMIFS(Ist_U_Umsatz,Ist_U_Monat,$A{r},Ist_U_Szen,"Ist")'
        else:
            ws_s.cell(r, 3, f'=SUMIFS(INDEX({PU_WERTE},0,$A{r}),{PU_PG},$B${titelzeile},{PU_GR},"Umsatz")')
            ist = f'SUMIFS(Ist_U_Umsatz,Ist_U_Monat,$A{r},Ist_U_PG,$B${titelzeile},Ist_U_Szen,"Ist")'
        ws_s.cell(r, 4, f'=IF({IST_DA.format(r=r)},{ist},"")')
        ws_s.cell(r, 5, f'=IF(D{r}="","",D{r}-C{r})')
        ws_s.cell(r, 6, f'=IF(D{r}="","",E{r}/C{r})')
        ws_s.cell(r, 7, f"=SUM(C${erste}:C{r})")
        ws_s.cell(r, 8, f'=IF(D{r}="","",SUM(D${erste}:D{r}))')
        ws_s.cell(r, 9, f'=IF(D{r}="","",H{r}-G{r})')
        ws_s.cell(r, 10, f'=IF(D{r}="","",I{r}/G{r})')
        for c in (3, 4, 5, 7, 8, 9):
            ws_s.cell(r, c).number_format = EURO
        for c in (6, 10):
            ws_s.cell(r, c).number_format = PROZENT
    r = erste + 12
    ws_s.cell(r, 2, "Summe").font = FETT
    ws_s.cell(r, 3, f"=SUM(C{erste}:C{r - 1})")
    ws_s.cell(r, 4, f"=SUM(D{erste}:D{r - 1})")
    for c in (3, 4):
        ws_s.cell(r, c).number_format = EURO
        ws_s.cell(r, c).font = FETT
        ws_s.cell(r, c).fill = SUMME_FUELLUNG
    summen_ist[block] = f"D{r}"
    zeile = r + 2

ws_s.cell(zeile, 2, "Kontrolle: Ist gesamt gleich Summe der Produktgruppen")
kontrollzelle(ws_s, zeile, 4, f"{summen_ist['gesamt']}-{summen_ist[1]}-{summen_ist[2]}-{summen_ist[3]}",
              "Soll-Ist: Ist gesamt gleich Summe der Produktgruppen")
ws_s.cell(zeile + 1, 2, "Kontrolle: Ist gesamt gleich Summe im Blatt Ist 2026")
kontrollzelle(ws_s, zeile + 1, 4, f'{summen_ist["gesamt"]}-SUMIFS(Ist_U_Umsatz,Ist_U_Szen,"Ist")',
              "Soll-Ist: Ist gesamt gleich Summe im Blatt Ist 2026")
breiten(ws_s, {"A": 8, "B": 14, "C": 13, "D": 13, "E": 13, "F": 12, "G": 13, "H": 13, "I": 14, "J": 14})
ws_s.freeze_panes = "A4"

# ---------------------------------------------------------------------------
# Blatt BAB (vor der DB-Rechnung, weil die DB-Rechnung die Umlage nutzt)
# ---------------------------------------------------------------------------

ws_b = wb.create_sheet("BAB")
ws_b["A1"] = "Betriebsabrechnungsbogen (BAB) mit einer Umlagestufe"
ws_b["A1"].font = TITEL
ws_b["A2"] = ("Die Hilfskostenstellen 210 und 220 geben ihre Kosten an 100, 110 und 120 ab. "
              "Schlüssel: Anzahl Mitarbeitende der drei Kostenstellen im Monat.")
ws_b["A4"] = "Monat (Auswahl)"
ws_b["A4"].font = FETT
c = ws_b["C4"]
c.value = 10
c.font = BLAU
c.fill = EINGABE_FUELLUNG
c.border = RAHMEN
dv_monat = DataValidation(type="list", formula1='"1,2,3,4,5,6,7,8,9,10,11,12"', allow_blank=False)
ws_b.add_data_validation(dv_monat)
dv_monat.add("C4")
ws_b["D4"] = "=INDEX({" + ",".join(f'"{m}"' for m in MONATE) + "},C4)"
ws_b["A5"] = "Szenario rechte Tabelle"
ws_b["A5"].font = FETT
ws_b["C5"] = '=IF(COUNTIFS(Ist_K_Monat,$C$4,Ist_K_Szen,"Ist")>0,"Ist","Forecast")'

KOSTENARTEN = ["Material", "Energie", "Personal", "Abschreibung", "Sonstiges"]
TYP = {ks: ("Hilfskostenstelle" if ks in HILFS else "Empfänger" if ks in KS_PG else "Übrige")
       for ks in KS_LISTE}


def bab_tabelle(start, titel, plan):
    ws_b.cell(start, 1, titel).font = UNTERTITEL
    ws_b.cell(start + 1, 1, "Typ").font = FETT
    ws_b.cell(start + 2, 1, "Kostenstelle").font = FETT
    kopf(ws_b, start + 3, ["Kostenart"] + KS_LISTE + ["Summe"])
    for j, ks in enumerate(KS_LISTE):
        ws_b.cell(start + 1, 2 + j, TYP[ks])
        c = ws_b.cell(start + 2, 2 + j, KS_NAME[ks])
        c.alignment = Alignment(wrap_text=True, vertical="top")
    hz = start + 3
    r = hz + 1
    for art in KOSTENARTEN:
        ws_b.cell(r, 1, art)
        for j in range(len(KS_LISTE)):
            col = spalte(2 + j)
            if plan:
                f = f"=SUMIFS(INDEX({PK_WERTE},0,$C$4),{PK_KS},{col}${hz},{PK_GRUPPE},$A{r})"
            else:
                f = (f"=SUMIFS(Ist_K_Betrag,Ist_K_Monat,$C$4,Ist_K_KS,{col}${hz},"
                     f"Ist_K_Gruppe,$A{r},Ist_K_Szen,$C$5)")
            ws_b.cell(r, 2 + j, f)
        r += 1
    z_primaer, z_abgabe, z_empfang, z_end, z_ma = r, r + 1, r + 2, r + 3, r + 4
    ws_b.cell(z_primaer, 1, "Primärkosten").font = FETT
    ws_b.cell(z_abgabe, 1, "Umlage abgegeben")
    ws_b.cell(z_empfang, 1, "Umlage erhalten (Sekundärkosten)")
    ws_b.cell(z_end, 1, "Endkosten nach Umlage").font = FETT
    ws_b.cell(z_ma, 1, "Schlüssel: Mitarbeitende")
    letzte_spalte = spalte(1 + len(KS_LISTE))
    summe_spalte = 2 + len(KS_LISTE)
    S = spalte(summe_spalte)
    for j, ks in enumerate(KS_LISTE):
        col = spalte(2 + j)
        typ = f"{col}${start + 1}"
        ws_b.cell(z_primaer, 2 + j, f"=SUM({col}{hz + 1}:{col}{z_primaer - 1})").font = FETT
        ws_b.cell(z_abgabe, 2 + j, f'=IF({typ}="Hilfskostenstelle",-{col}{z_primaer},0)')
        if plan:
            ma = f"INDEX({PMA_WERTE},MATCH({col}${hz},{PMA_KS},0),$C$4)"
        else:
            ma = f"SUMIFS(Ist_P_Anzahl,Ist_P_Monat,$C$4,Ist_P_KS,{col}${hz},Ist_P_Szen,$C$5)"
        ws_b.cell(z_ma, 2 + j, f'=IF({typ}="Empfänger",{ma},0)')
        ws_b.cell(z_empfang, 2 + j, f'=IF({typ}="Empfänger",-${S}${z_abgabe}*{col}{z_ma}/${S}${z_ma},0)')
        ws_b.cell(z_end, 2 + j, f"={col}{z_primaer}+{col}{z_abgabe}+{col}{z_empfang}").font = FETT
    for rr in range(hz + 1, z_ma + 1):
        ws_b.cell(rr, summe_spalte, f"=SUM(B{rr}:{letzte_spalte}{rr})").font = FETT
        for cc in range(2, summe_spalte + 1):
            ws_b.cell(rr, cc).number_format = EURO if rr != z_ma else "0"
    for cc in range(1, summe_spalte + 1):
        ws_b.cell(z_end, cc).fill = SUMME_FUELLUNG
    kontrollzelle(ws_b, z_ma + 1, 2, f"{S}{z_abgabe}+{S}{z_empfang}",
                  f"BAB {titel}: Umlage summiert auf null")
    ws_b.cell(z_ma + 1, 3, "Umlage summiert auf null")
    kontrollzelle(ws_b, z_ma + 2, 2, f"{S}{z_end}-{S}{z_primaer}",
                  f"BAB {titel}: Endkosten gleich Primärkosten")
    ws_b.cell(z_ma + 2, 3, "Endkosten gleich Primärkosten")
    return z_ma + 4


naechste = bab_tabelle(7, "Plan", plan=True)
naechste = bab_tabelle(naechste, "Ist oder Forecast", plan=False)

# Monatliche Umlage für die DB-Rechnung
ws_b.cell(naechste, 1, "Umlage je Monat (Grundlage für die DB-Rechnung)").font = UNTERTITEL
UMLAGE = {}
naechste += 1
for titel, plan in (("Plan", True), ("Ist oder Forecast", False)):
    ws_b.cell(naechste, 1, titel).font = FETT
    hz = naechste + 1
    kopf(ws_b, hz, ["Monat", "Szenario", 210, 220, 100, 110, 120, 100, 110, 120, "Kontrolle"])
    ws_b.cell(hz - 1, 3, "Kosten Hilfskostenstellen")
    ws_b.cell(hz - 1, 5, "Mitarbeitende")
    ws_b.cell(hz - 1, 8, "Umlage erhalten")
    erste = hz + 1
    for m in range(1, 13):
        r = erste + m - 1
        ws_b.cell(r, 1, m)
        if plan:
            ws_b.cell(r, 2, "Plan")
        else:
            ws_b.cell(r, 2, f'=IF(COUNTIFS(Ist_K_Monat,$A{r},Ist_K_Szen,"Ist")>0,"Ist","Forecast")')
        for cc in (3, 4):
            col = spalte(cc)
            if plan:
                f = f"=SUMIFS(INDEX({PK_WERTE},0,$A{r}),{PK_KS},{col}${hz})"
            else:
                f = f"=SUMIFS(Ist_K_Betrag,Ist_K_Monat,$A{r},Ist_K_KS,{col}${hz},Ist_K_Szen,$B{r})"
            ws_b.cell(r, cc, f).number_format = EURO
        for cc in (5, 6, 7):
            col = spalte(cc)
            if plan:
                f = f"=INDEX({PMA_WERTE},MATCH({col}${hz},{PMA_KS},0),$A{r})"
            else:
                f = f"=SUMIFS(Ist_P_Anzahl,Ist_P_Monat,$A{r},Ist_P_KS,{col}${hz},Ist_P_Szen,$B{r})"
            ws_b.cell(r, cc, f)
        for cc, quelle in ((8, "E"), (9, "F"), (10, "G")):
            ws_b.cell(r, cc, f"=($C{r}+$D{r})*{quelle}{r}/SUM($E{r}:$G{r})").number_format = EURO
        c = ws_b.cell(r, 11, f'=IF(ABS(H{r}+I{r}+J{r}-C{r}-D{r})<1,"OK","Fehler")')
        c.fill = KONTROLLE_FUELLUNG
    UMLAGE[plan] = (hz, erste, erste + 11)
    r = erste + 12
    ws_b.cell(r, 2, "Alle Monate")
    c = ws_b.cell(r, 11, f'=IF(COUNTIF(K{erste}:K{erste + 11},"Fehler")=0,"OK","Fehler")')
    c.font = FETT
    c.fill = KONTROLLE_FUELLUNG
    kontrollen.append((f"BAB Umlage je Monat {titel}: Umlage gleich Kosten der Hilfskostenstellen",
                       "BAB", f"K{r}"))
    naechste = r + 2

breiten(ws_b, {"A": 30})
for cc in range(2, 13):
    ws_b.column_dimensions[spalte(cc)].width = 14

# ---------------------------------------------------------------------------
# Blatt DB-Rechnung
# ---------------------------------------------------------------------------

ws_d = wb.create_sheet("DB-Rechnung")
ws_d["A1"] = "Mehrstufige Deckungsbeitragsrechnung je Produktgruppe"
ws_d["A1"].font = TITEL
ws_d["A2"] = ("DB I = Umsatz minus variable Kosten. DB II = DB I minus fixe Kosten der "
              "Fertigungskostenstelle nach Umlage. EBIT = Summe DB II minus Kosten der übrigen Kostenstellen.")

BLOCK_SPALTEN = ["Umsatz", "Variable Kosten", "DB I", "Fixe Kosten direkt", "Umlage", "DB II"]
DB = {}


def db_tabelle(start, plan):
    titel = "Plan 2026" if plan else "Ist 2026 und Forecast"
    ws_d.cell(start, 1, titel).font = UNTERTITEL
    h1, h2, hz = start + 1, start + 2, start + 3
    ws_d.cell(h1, 1, "PG und KS").font = FETT
    kopf_werte = ["Monat", "Szenario"]
    for g in (1, 2, 3):
        c0 = 3 + (g - 1) * 6
        ws_d.cell(h1, c0, g).font = FETT
        ws_d.cell(h1, c0 + 1, PG_KS[g]).font = FETT
        ws_d.cell(h2, c0, PG_NAME[g]).font = UNTERTITEL
        kopf_werte += BLOCK_SPALTEN
    kopf_werte += ["Summe DB I", "Summe DB II", "Kosten übrige KS", "Kosten gesamt", "EBIT",
                   "EBIT-Marge", "Kontrolle EBIT"]
    kopf(ws_d, hz, kopf_werte)
    erste = hz + 1
    uhz, uerste, _ = UMLAGE[plan]
    for m in range(1, 13):
        r = erste + m - 1
        ws_d.cell(r, 1, m)
        if plan:
            ws_d.cell(r, 2, "Plan")
        else:
            ws_d.cell(r, 2, f'=IF(COUNTIFS(Ist_K_Monat,$A{r},Ist_K_Szen,"Ist")>0,"Ist","Forecast")')
        var_teile, fix_teile = [], []
        for g in (1, 2, 3):
            c0 = 3 + (g - 1) * 6
            pg = f"${spalte(c0)}${h1}"
            ks = f"${spalte(c0 + 1)}${h1}"
            U, V, D1, F, L, D2 = (spalte(c0 + i) for i in range(6))
            if plan:
                fu = f'=SUMIFS(INDEX({PU_WERTE},0,$A{r}),{PU_PG},{pg},{PU_GR},"Umsatz")'
                fv = f'=SUMIFS(INDEX({PK_WERTE},0,$A{r}),{PK_KS},{ks},{PK_ART},"variabel")'
                ff = f'=SUMIFS(INDEX({PK_WERTE},0,$A{r}),{PK_KS},{ks},{PK_ART},"fix")'
            else:
                fu = f"=SUMIFS(Ist_U_Umsatz,Ist_U_Monat,$A{r},Ist_U_PG,{pg},Ist_U_Szen,$B{r})"
                fv = (f'=SUMIFS(Ist_K_Betrag,Ist_K_Monat,$A{r},Ist_K_KS,{ks},'
                      f'Ist_K_Art,"variabel",Ist_K_Szen,$B{r})')
                ff = (f'=SUMIFS(Ist_K_Betrag,Ist_K_Monat,$A{r},Ist_K_KS,{ks},'
                      f'Ist_K_Art,"fix",Ist_K_Szen,$B{r})')
            fl = (f"=INDEX(BAB!$H${uerste}:$J${uerste + 11},$A{r},"
                  f"MATCH({ks},BAB!$H${uhz}:$J${uhz},0))")
            ws_d.cell(r, c0, fu)
            ws_d.cell(r, c0 + 1, fv)
            ws_d.cell(r, c0 + 2, f"={U}{r}-{V}{r}")
            ws_d.cell(r, c0 + 3, ff)
            ws_d.cell(r, c0 + 4, fl)
            ws_d.cell(r, c0 + 5, f"={D1}{r}-{F}{r}-{L}{r}")
            var_teile.append(f"{V}{r}")
            fix_teile.append(f"{F}{r}")
        if plan:
            ges = f"=SUM(INDEX({PK_WERTE},0,$A{r}))"
        else:
            ges = f"=SUMIFS(Ist_K_Betrag,Ist_K_Monat,$A{r},Ist_K_Szen,$B{r})"
        ws_d.cell(r, 21, f"=E{r}+K{r}+Q{r}")
        ws_d.cell(r, 22, f"=H{r}+N{r}+T{r}")
        ws_d.cell(r, 24, ges)
        ws_d.cell(r, 23, f"=X{r}-{'-'.join(var_teile + fix_teile)}-BAB!C{uerste + m - 1}-BAB!D{uerste + m - 1}")
        ws_d.cell(r, 25, f"=C{r}+I{r}+O{r}-X{r}")
        ws_d.cell(r, 26, f"=Y{r}/(C{r}+I{r}+O{r})")
        c = ws_d.cell(r, 27, f'=IF(ABS(Y{r}-(V{r}-W{r}))<1,"OK","Fehler")')
        c.fill = KONTROLLE_FUELLUNG
        for cc in range(3, 26):
            ws_d.cell(r, cc).number_format = EURO
        ws_d.cell(r, 26).number_format = PROZENT
    letzte = erste + 11
    r = letzte + 1
    ws_d.cell(r, 2, "Jahr").font = FETT
    for cc in range(3, 26):
        col = spalte(cc)
        c = ws_d.cell(r, cc, f"=SUM({col}{erste}:{col}{letzte})")
        c.number_format = EURO
        c.font = FETT
        c.fill = SUMME_FUELLUNG
    ws_d.cell(r, 26, f"=Y{r}/(C{r}+I{r}+O{r})").number_format = PROZENT
    c = ws_d.cell(r, 27, f'=IF(COUNTIF(AA{erste}:AA{letzte},"Fehler")=0,"OK","Fehler")')
    c.font = FETT
    c.fill = KONTROLLE_FUELLUNG
    kontrollen.append((f"DB-Rechnung {titel}: EBIT gleich Summe DB II minus Kosten übrige KS",
                       "DB-Rechnung", f"AA{r}"))
    DB[plan] = (erste, letzte, r)
    return r + 3


naechste = db_tabelle(4, plan=True)
db_tabelle(naechste, plan=False)

# Zeile mit YTD-Werten bis zum letzten Ist-Monat
ist_erste, ist_letzte, ist_jahr = DB[False]
plan_erste, plan_letzte, plan_jahr = DB[True]
ws_d.cell(ist_jahr + 1, 2, "Ist YTD").font = FETT
ws_d.cell(plan_jahr + 1, 2, "Plan YTD").font = FETT
ws_d.cell(plan_jahr + 1, 1, f'=COUNTIF($B${ist_erste}:$B${ist_letzte},"Ist")')
ws_d.cell(plan_jahr + 1, 1).number_format = "0"
for cc in range(3, 26):
    col = spalte(cc)
    c = ws_d.cell(ist_jahr + 1, cc, f'=SUMIFS({col}{ist_erste}:{col}{ist_letzte},$B${ist_erste}:$B${ist_letzte},"Ist")')
    c.number_format = EURO
    c = ws_d.cell(plan_jahr + 1, cc,
                  f'=SUMIFS({col}{plan_erste}:{col}{plan_letzte},$A${plan_erste}:$A${plan_letzte},"<="&$A${plan_jahr + 1})')
    c.number_format = EURO
ws_d.cell(plan_jahr + 1, 26, f"=Y{plan_jahr + 1}/(C{plan_jahr + 1}+I{plan_jahr + 1}+O{plan_jahr + 1})").number_format = PROZENT
ws_d.cell(ist_jahr + 1, 26, f"=Y{ist_jahr + 1}/(C{ist_jahr + 1}+I{ist_jahr + 1}+O{ist_jahr + 1})").number_format = PROZENT

breiten(ws_d, {"A": 9, "B": 10})
for cc in range(3, 28):
    ws_d.column_dimensions[spalte(cc)].width = 12.5
ws_d.freeze_panes = "C4"

# ---------------------------------------------------------------------------
# Blatt Abweichungen
# ---------------------------------------------------------------------------

ws_ab = wb.create_sheet("Abweichungen")
ws_ab["A1"] = "Umsatzabweichung 2026 zerlegt in Preis, Volumen und Mix"
ws_ab["A1"].font = TITEL
ws_ab["A2"] = ("Preis = Summe (Ist-Preis minus Plan-Preis) mal Ist-Menge. "
               "Volumen = (Ist-Menge gesamt minus Plan-Menge gesamt) mal Plan-Durchschnittspreis. "
               "Mix = Summe (Ist-Anteil minus Plan-Anteil) mal Ist-Menge gesamt mal "
               "(Plan-Preis minus Plan-Durchschnittspreis).")
HZ = 5
for i, titel in enumerate(["Plan-Menge", "Ist-Menge", "Plan-Umsatz", "Ist-Umsatz", "Plan-Preis", "Ist-Preis"]):
    c0 = 3 + i * 3
    ws_ab.cell(3, c0, titel).font = UNTERTITEL
    for g in (1, 2, 3):
        ws_ab.cell(4, c0 + g - 1, g).font = FETT
kopf(ws_ab, HZ, ["Monat", "Ist vorhanden"] + [PG_NAME[g] for g in (1, 2, 3)] * 6 +
     ["Plan-Menge gesamt", "Ist-Menge gesamt", "Plan-Umsatz gesamt", "Ist-Umsatz gesamt",
      "Plan-Durchschnittspreis", "Preisabweichung", "Volumenabweichung", "Mixabweichung",
      "Gesamtabweichung", "Kontrolle Differenz", "Status"])
AB_ERSTE = HZ + 1
for m in range(1, 13):
    r = AB_ERSTE + m - 1
    ws_ab.cell(r, 1, m)
    ws_ab.cell(r, 2, f"={IST_DA.format(r=r)}")
    for g in (1, 2, 3):
        col = lambda c0: spalte(c0 + g - 1)  # noqa: E731
        pgz = lambda c0: f"{col(c0)}$4"  # noqa: E731
        ws_ab.cell(r, 3 + g - 1, f'=SUMIFS(INDEX({PU_WERTE},0,$A{r}),{PU_PG},{pgz(3)},{PU_GR},"Menge")')
        ws_ab.cell(r, 6 + g - 1, f'=IF($B{r},SUMIFS(Ist_U_Menge,Ist_U_Monat,$A{r},Ist_U_PG,{pgz(6)},Ist_U_Szen,"Ist"),"")')
        ws_ab.cell(r, 9 + g - 1, f'=SUMIFS(INDEX({PU_WERTE},0,$A{r}),{PU_PG},{pgz(9)},{PU_GR},"Umsatz")')
        ws_ab.cell(r, 12 + g - 1, f'=IF($B{r},SUMIFS(Ist_U_Umsatz,Ist_U_Monat,$A{r},Ist_U_PG,{pgz(12)},Ist_U_Szen,"Ist"),"")')
        ws_ab.cell(r, 15 + g - 1, f"={col(9)}{r}/{col(3)}{r}")
        ws_ab.cell(r, 18 + g - 1, f'=IF($B{r},IF({col(6)}{r}=0,{col(15)}{r},{col(12)}{r}/{col(6)}{r}),"")')
    ws_ab.cell(r, 21, f"=SUM(C{r}:E{r})")
    ws_ab.cell(r, 22, f'=IF($B{r},SUM(F{r}:H{r}),"")')
    ws_ab.cell(r, 23, f"=SUM(I{r}:K{r})")
    ws_ab.cell(r, 24, f'=IF($B{r},SUM(L{r}:N{r}),"")')
    ws_ab.cell(r, 25, f"=W{r}/U{r}")
    ws_ab.cell(r, 26, f'=IF($B{r},SUMPRODUCT(R{r}:T{r}-O{r}:Q{r},F{r}:H{r}),"")')
    ws_ab.cell(r, 27, f'=IF($B{r},(V{r}-U{r})*Y{r},"")')
    ws_ab.cell(r, 28, f'=IF($B{r},SUMPRODUCT(F{r}:H{r}/V{r}-C{r}:E{r}/U{r},O{r}:Q{r}-Y{r})*V{r},"")')
    ws_ab.cell(r, 29, f'=IF($B{r},X{r}-W{r},"")')
    ws_ab.cell(r, 30, f'=IF($B{r},Z{r}+AA{r}+AB{r}-AC{r},"")')
    c = ws_ab.cell(r, 31, f'=IF($B{r},IF(ABS(AD{r})<1,"OK","Fehler"),"")')
    c.fill = KONTROLLE_FUELLUNG
    for cc in list(range(3, 15)) + list(range(21, 25)) + list(range(26, 31)):
        ws_ab.cell(r, cc).number_format = EURO
    for cc in list(range(15, 21)) + [25]:
        ws_ab.cell(r, cc).number_format = EURO2
AB_LETZTE = AB_ERSTE + 11
r = AB_LETZTE + 1
ws_ab.cell(r, 2, "Summe YTD").font = FETT
for cc in range(26, 31):
    col = spalte(cc)
    c = ws_ab.cell(r, cc, f"=SUM({col}{AB_ERSTE}:{col}{AB_LETZTE})")
    c.number_format = EURO
    c.font = FETT
    c.fill = SUMME_FUELLUNG
c = ws_ab.cell(r, 31, f'=IF(COUNTIF(AE{AB_ERSTE}:AE{AB_LETZTE},"Fehler")=0,"OK","Fehler")')
c.font = FETT
c.fill = KONTROLLE_FUELLUNG
kontrollen.append(("Abweichungen: Preis plus Volumen plus Mix gleich Gesamt (jeder Monat)",
                   "Abweichungen", f"AE{r}"))
ws_ab.cell(r + 1, 25, "Kontrolle Summe YTD")
kontrollzelle(ws_ab, r + 1, 26, f"Z{r}+AA{r}+AB{r}-AC{r}",
              "Abweichungen: Summe YTD Preis plus Volumen plus Mix gleich Gesamt")
breiten(ws_ab, {"A": 8, "B": 10})
for cc in range(3, 32):
    ws_ab.column_dimensions[spalte(cc)].width = 12.5
ws_ab.freeze_panes = "C6"

# ---------------------------------------------------------------------------
# Blatt Forecast
# ---------------------------------------------------------------------------

ws_f = wb.create_sheet("Forecast")
ws_f["A1"] = "Rolling Forecast 2026: Ist Januar bis Oktober plus Forecast November und Dezember"
ws_f["A1"].font = TITEL
ws_f["A2"] = ("Forecast = Mittel der letzten drei Ist-Monate mal Saisonfaktor. E1, E2, E4 und E5 laufen weiter, "
              "E3 und E6 nicht. Der Szenario-Schalter wirkt nur auf die Forecast-Monate.")
ws_f["A4"] = "Szenario"
ws_f["A4"].font = FETT
c = ws_f["C4"]
c.value = "Basis"
c.font = BLAU
c.fill = EINGABE_FUELLUNG
c.border = RAHMEN
dv_sz = DataValidation(type="list", formula1='"Basis,Gut,Schlecht"', allow_blank=False)
ws_f.add_data_validation(dv_sz)
dv_sz.add("C4")
name_anlegen("Szenario_Wahl", "Forecast", "$C$4")
ws_f["A5"] = "Umsatzfaktor"
ws_f["C5"] = "=INDEX(Faktor_Umsatz,MATCH(Szenario_Wahl,Szenarien,0))"
ws_f["A6"] = "Materialfaktor"
ws_f["C6"] = "=INDEX(Faktor_Material,MATCH(Szenario_Wahl,Szenarien,0))"
for z in ("C5", "C6"):
    ws_f[z].number_format = "0.00"

FHZ = 8
kopf(ws_f, FHZ, ["Monat", "Szenario", "Plan Umsatz", "Umsatz Ist und Forecast", "Abweichung Umsatz",
                 "Plan EBIT", "Material", "Energie", "Fixe Kosten", "EBIT Ist und Forecast",
                 "Abweichung EBIT"])
F_ERSTE = FHZ + 1
for m in range(1, 13):
    r = F_ERSTE + m - 1
    ws_f.cell(r, 1, m)
    ws_f.cell(r, 2, f'=IF(COUNTIFS(Ist_U_Monat,$A{r},Ist_U_Szen,"Ist")>0,"Ist","Forecast")')
    ws_f.cell(r, 3, f"=INDEX('Plan 2026'!$G${P_UMSATZ_GES}:$R${P_UMSATZ_GES},1,$A{r})")
    ws_f.cell(r, 4, f'=SUMIFS(Ist_U_Umsatz,Ist_U_Monat,$A{r},Ist_U_Szen,$B{r})*IF($B{r}="Forecast",$C$5,1)')
    ws_f.cell(r, 5, f"=D{r}-C{r}")
    ws_f.cell(r, 6, f"='DB-Rechnung'!Y{plan_erste + m - 1}")
    ws_f.cell(r, 7, f'=SUMIFS(Ist_K_Betrag,Ist_K_Monat,$A{r},Ist_K_Gruppe,"Material",Ist_K_Szen,$B{r})'
                    f'*IF($B{r}="Forecast",$C$5*$C$6,1)')
    ws_f.cell(r, 8, f'=SUMIFS(Ist_K_Betrag,Ist_K_Monat,$A{r},Ist_K_Gruppe,"Energie",Ist_K_Szen,$B{r})'
                    f'*IF($B{r}="Forecast",$C$5,1)')
    ws_f.cell(r, 9, f'=SUMIFS(Ist_K_Betrag,Ist_K_Monat,$A{r},Ist_K_Art,"fix",Ist_K_Szen,$B{r})')
    ws_f.cell(r, 10, f"=D{r}-G{r}-H{r}-I{r}")
    ws_f.cell(r, 11, f"=J{r}-F{r}")
    for cc in range(3, 12):
        ws_f.cell(r, cc).number_format = EURO
F_LETZTE = F_ERSTE + 11
r = F_LETZTE + 1
ws_f.cell(r, 2, "Jahr 2026").font = FETT
for cc in range(3, 12):
    col = spalte(cc)
    c = ws_f.cell(r, cc, f"=SUM({col}{F_ERSTE}:{col}{F_LETZTE})")
    c.number_format = EURO
    c.font = FETT
    c.fill = SUMME_FUELLUNG
F_JAHR = r
ws_f.cell(r + 1, 2, "EBIT-Marge")
ws_f.cell(r + 1, 6, f"=F{r}/C{r}").number_format = PROZENT
ws_f.cell(r + 1, 10, f"=J{r}/D{r}").number_format = PROZENT

r = F_JAHR + 3
ws_f.cell(r, 1, "Davon Mehrkosten Aluminium im Forecast (E1)").font = FETT
ws_f.cell(r, 10, '=SUMIFS(Ist_K_Betrag,Ist_K_Konto,Konto_Aluminium,Ist_K_Szen,"Forecast")'
                 '*Alu_Aufschlag/(1+Alu_Aufschlag)*$C$5*$C$6').number_format = EURO

r += 2
ws_f.cell(r, 1, "Vergleich der drei Szenarien (Jahr 2026)").font = UNTERTITEL
kopf(ws_f, r + 1, ["Szenario", "", "Umsatzfaktor", "Materialfaktor", "Umsatz Jahr", "EBIT Jahr",
                   "EBIT gegen Plan", "EBIT-Marge"])
ist_u = f'SUMIFS($D${F_ERSTE}:$D${F_LETZTE},$B${F_ERSTE}:$B${F_LETZTE},"Ist")'
ist_e = f'SUMIFS($J${F_ERSTE}:$J${F_LETZTE},$B${F_ERSTE}:$B${F_LETZTE},"Ist")'
fc_u = 'SUMIFS(Ist_U_Umsatz,Ist_U_Szen,"Forecast")'
fc_m = 'SUMIFS(Ist_K_Betrag,Ist_K_Gruppe,"Material",Ist_K_Szen,"Forecast")'
fc_en = 'SUMIFS(Ist_K_Betrag,Ist_K_Gruppe,"Energie",Ist_K_Szen,"Forecast")'
fc_fix = 'SUMIFS(Ist_K_Betrag,Ist_K_Art,"fix",Ist_K_Szen,"Forecast")'
for i, sz in enumerate(["Basis", "Gut", "Schlecht"]):
    rr = r + 2 + i
    ws_f.cell(rr, 1, sz)
    ws_f.cell(rr, 3, f"=INDEX(Faktor_Umsatz,MATCH($A{rr},Szenarien,0))").number_format = "0.00"
    ws_f.cell(rr, 4, f"=INDEX(Faktor_Material,MATCH($A{rr},Szenarien,0))").number_format = "0.00"
    ws_f.cell(rr, 5, f"={ist_u}+{fc_u}*C{rr}").number_format = EURO
    ws_f.cell(rr, 6, f"={ist_e}+{fc_u}*C{rr}-{fc_m}*C{rr}*D{rr}-{fc_en}*C{rr}-{fc_fix}").number_format = EURO
    ws_f.cell(rr, 7, f"=F{rr}-$F${F_JAHR}").number_format = EURO
    ws_f.cell(rr, 8, f"=F{rr}/E{rr}").number_format = PROZENT

rr = r + 6
ws_f.cell(rr, 1, "Kontrolle: im Szenario Basis gleich EBIT Ist und Forecast aus der DB-Rechnung")
c = ws_f.cell(rr, 10, f"=IF(ABS(F{r + 2}-'DB-Rechnung'!Y{ist_jahr})<1,\"OK\",\"Fehler\")")
c.font = FETT
c.fill = KONTROLLE_FUELLUNG
kontrollen.append(("Forecast: Szenario Basis gleich EBIT Ist und Forecast der DB-Rechnung",
                   "Forecast", f"J{rr}"))
ws_f.cell(rr + 1, 1, "Kontrolle: Plan EBIT gleich EBIT im Blatt Plan 2026")
kontrollzelle(ws_f, rr + 1, 10, f"F{F_JAHR}-'Plan 2026'!S{P_EBIT}",
              "Forecast: Plan EBIT gleich EBIT im Blatt Plan 2026")
breiten(ws_f, {"A": 12, "B": 11})
for cc in range(3, 12):
    ws_f.column_dimensions[spalte(cc)].width = 15
ws_f.freeze_panes = "A9"

# ---------------------------------------------------------------------------
# Deckblatt füllen
# ---------------------------------------------------------------------------

ws = ws_deck
ws["A1"] = "Controlling-Modell Musterwerk Leinetal GmbH (fiktiv)"
ws["A1"].font = Font(bold=True, size=16, color="1F3864")
ws["A2"] = "Hinweis: Alle Daten sind fiktiv und mit Python erzeugt."
ws["A2"].font = Font(bold=True, color="C00000")
ws["A4"] = "Zweck"
ws["A4"].font = UNTERTITEL
ws["A5"] = ("Monatliches Controlling für 2026: Plan und Ist vergleichen, Abweichungen erklären, "
            "Forecast anpassen und an die Geschäftsführung berichten.")

ws["A7"] = "Inhalt"
ws["A7"].font = UNTERTITEL
inhalt = [
    ("Annahmen", "Alle Eingaben für den Plan 2026 und die Szenarien"),
    ("Plan 2026", "Budget nach Monat, Produktgruppe und Kostenstelle, nur Formeln"),
    ("Ist 2026", "Feste Ist-Werte Januar bis Oktober und Forecast November und Dezember aus CSV"),
    ("Soll-Ist", "Umsatz je Monat und kumuliert, absolut und in Prozent"),
    ("BAB", "Betriebsabrechnungsbogen mit Umlage der Hilfskostenstellen 210 und 220"),
    ("DB-Rechnung", "DB I und DB II je Produktgruppe, EBIT"),
    ("Abweichungen", "Umsatzabweichung zerlegt in Preis, Volumen und Mix"),
    ("Forecast", "Ist plus Forecast gegen Plan mit Szenario-Schalter Basis, Gut, Schlecht"),
]
kopf(ws, 8, ["Blatt", "Inhalt"])
for i, (blatt, text) in enumerate(inhalt):
    c = ws.cell(9 + i, 1, blatt)
    c.hyperlink = f"#'{blatt}'!A1"
    c.font = Font(color="0563C1", underline="single")
    ws.cell(9 + i, 2, text)

r = 9 + len(inhalt) + 1
ws.cell(r, 1, "Farben").font = UNTERTITEL
c = ws.cell(r + 1, 1, "Eingabe")
c.font = BLAU
c.fill = EINGABE_FUELLUNG
ws.cell(r + 1, 2, "Blaue Schrift auf hellgelbem Grund. Nur im Blatt Annahmen und in den Auswahlzellen.")
c = ws.cell(r + 2, 1, "Kontrolle")
c.fill = KONTROLLE_FUELLUNG
ws.cell(r + 2, 2, "Zeigt OK oder Fehler. Toleranz 1 Euro.")

r += 4
ws.cell(r, 1, "Ist-Daten per Power Query aktualisieren").font = UNTERTITEL
schritte = [
    "1. Daten, Daten abrufen, Aus Text/CSV wählen und daten/roh/fakt_umsatz.csv öffnen.",
    "2. Im Power-Query-Editor nach Jahr 2026 und Szenario Ist oder Forecast filtern. Spalte monat aus datum ableiten.",
    "3. Schließen und laden in ein neues Blatt. Die Spalten in dieselbe Reihenfolge wie im Blatt Ist 2026 bringen.",
    "4. Dasselbe für fakt_kosten.csv (mit Spalten kontogruppe und art aus dim_konto.csv) und fakt_personal.csv.",
    "5. Die Namen Ist_U_..., Ist_K_... und Ist_P_... im Namens-Manager auf die neuen Tabellenspalten legen.",
]
for i, s in enumerate(schritte):
    ws.cell(r + 1 + i, 1, s)

r += len(schritte) + 2
ws.cell(r, 1, "Zusammenfassung aller Kontrollen").font = UNTERTITEL
kopf(ws, r + 1, ["Kontrolle", "Blatt", "Ergebnis"])
erste = r + 2
for i, (text, blatt, zelle) in enumerate(kontrollen):
    ws.cell(erste + i, 1, text)
    ws.cell(erste + i, 2, blatt)
    c = ws.cell(erste + i, 3, f"='{blatt}'!{zelle}")
    c.fill = KONTROLLE_FUELLUNG
    c.alignment = Alignment(horizontal="center")
letzte = erste + len(kontrollen) - 1
ws.cell(letzte + 2, 1, "Gesamtergebnis").font = FETT
c = ws.cell(letzte + 2, 3, f'=IF(COUNTIF(C{erste}:C{letzte},"OK")=ROWS(C{erste}:C{letzte}),"Alle Kontrollen OK","Fehler vorhanden")')
c.font = FETT
c.fill = KONTROLLE_FUELLUNG
breiten(ws, {"A": 72, "B": 70, "C": 20})

wb.calculation.fullCalcOnLoad = True
wb.save(ZIEL)
print(f"Gespeichert: {ZIEL}")
print(f"Kontrollen: {len(kontrollen)}")
