"""
Schreibt den Monatsbericht Oktober 2026 der Musterwerk Leinetal GmbH (fiktiv).

Alle Zahlen kommen aus den Views in daten/controlling.db (v_kpi, v_abweichungen_gruppe,
v_deckungsbeitrag), aus fakt_kosten, fakt_umsatz und aus daten/roh/annahmen_plan_2026.csv.
Nichts wird von Hand eingetragen.
Ergebnis: bericht/Monatsbericht_2026-10.pdf (eine Seite) und bericht/Monatsbericht_2026-10.md
Die Stichprobe für den Abgleich mit SQL und Excel steht nur im Prüfprotokoll, nicht im Bericht.
"""

import csv
import sqlite3
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from protokoll import abschnitt_schreiben

BASIS = Path(__file__).resolve().parent.parent
DB = BASIS / "daten" / "controlling.db"
ANNAHMEN = BASIS / "daten" / "roh" / "annahmen_plan_2026.csv"
ZIEL = BASIS / "bericht"
ZIEL.mkdir(exist_ok=True)
JAHR, MONAT = 2026, 10
STICHPROBE = {1: "Januar", 6: "Juni", 10: "Oktober"}

con = sqlite3.connect(DB)
con.row_factory = sqlite3.Row


def eins(sql, *parameter):
    return con.execute(sql, parameter).fetchone()


annahmen = {}
with ANNAHMEN.open(encoding="utf-8") as f:
    for z in csv.DictReader(f):
        annahmen[(z["parameter"], z["schluessel"])] = float(z["wert"])
SAISON = {m: annahmen[("Saisonfaktor", str(m))] for m in range(1, 13)}
SZENARIEN = {s: (annahmen[("Szenario_Umsatz", s)], annahmen[("Szenario_Material", s)])
             for s in ("Basis", "Gut", "Schlecht")}

# ---------------------------------------------------------------------------
# Zahlenformat: T€ und Mio. € mit einer Nachkommastelle
# ---------------------------------------------------------------------------


NB = "\u00a0"  # geschützte Leerstelle, damit Zahl und Einheit nicht getrennt werden


def deutsch(text):
    return text.replace(",", "X").replace(".", ",").replace("X", ".")


def t_rund(wert):
    """Wert in ganzen T€, so wie er im Bericht steht."""
    return round(wert / 1000)


def tsd(wert):
    return deutsch(f"{t_rund(wert):,}") + NB + "T€"


def tsd_lesen(text):
    """Liest eine angezeigte T€-Zahl zurück, zum Beispiel '+1.234 T€' oder '-7 T€'."""
    return int(text.replace(NB, " ").replace("T€", "").replace(".", "").replace("+", "").strip())


def groesster_rest(werte, summe):
    """Rundet Werte auf ganze T€ und verteilt die Rundungsdifferenz auf die Positionen mit dem größten Rest,
    damit die gerundeten Positionen die gerundete Summe ergeben."""
    exakt = [w / 1000 for w in werte]
    gerundet = [round(x) for x in exakt]
    differenz = t_rund(summe) - sum(gerundet)
    schritt = 1 if differenz > 0 else -1
    reste = sorted(range(len(exakt)), key=lambda i: (exakt[i] - gerundet[i]) * schritt, reverse=True)
    for i in reste[:abs(differenz)]:
        gerundet[i] += schritt
    return gerundet


def mio(wert):
    return deutsch(f"{wert / 1e6:,.1f}") + NB + "Mio." + NB + "€"


def prozent(wert, stellen=1):
    return deutsch(f"{wert:.{stellen}f}") + NB + "%"


def pp(wert):
    return deutsch(f"{wert:.1f}") + NB + "Pp."


def vorzeichen(text, wert):
    return ("+" if round(wert, 6) > 0 else "") + text


def s_tsd(wert):
    return vorzeichen(tsd(wert), wert) if round(wert / 1000) != 0 else "0" + NB + "T€"


# ---------------------------------------------------------------------------
# Kennzahlen Monat und YTD
# ---------------------------------------------------------------------------

def kpi_monat(szenario, jahr=JAHR, monat=MONAT):
    return eins("SELECT * FROM v_kpi WHERE jahr = ? AND monat = ? AND szenario = ?", jahr, monat, szenario)


def kpi_ytd(szenario, jahr=JAHR):
    z = eins("""SELECT SUM(umsatz) AS umsatz, SUM(db1) AS db1, SUM(ebit) AS ebit,
                       SUM(materialkosten) AS material, SUM(personalkosten) AS personal,
                       SUM(mitarbeitende) AS ma_monate
                FROM v_kpi WHERE jahr = ? AND monat <= ? AND szenario = ?""", jahr, MONAT, szenario)
    return {"Umsatz": z["umsatz"], "DB I": z["db1"], "DB-Marge": 100 * z["db1"] / z["umsatz"],
            "EBIT": z["ebit"], "EBIT-Marge": 100 * z["ebit"] / z["umsatz"],
            "Materialquote": 100 * z["material"] / z["umsatz"],
            "Personalquote": 100 * z["personal"] / z["umsatz"],
            # Umsatz geteilt durch durchschnittliche Köpfe, auf zwölf Monate hochgerechnet
            "Umsatz je Kopf p. a.": 12 * z["umsatz"] / z["ma_monate"]}


def kpi_dict(z):
    return {"Umsatz": z["umsatz"], "DB I": z["db1"], "DB-Marge": z["db1_marge_prozent"],
            "EBIT": z["ebit"], "EBIT-Marge": z["ebit_marge_prozent"],
            "Materialquote": z["materialquote_prozent"], "Personalquote": z["personalquote_prozent"],
            "Umsatz je Kopf p. a.": z["umsatz_je_kopf_jahr"]}


monat = {s: kpi_dict(kpi_monat(s)) for s in ("Ist", "Plan")}
monat["Vorjahr"] = kpi_dict(kpi_monat("Ist", JAHR - 1))
ytd = {"Ist": kpi_ytd("Ist"), "Plan": kpi_ytd("Plan"), "Vorjahr": kpi_ytd("Ist", JAHR - 1)}

PROZENT_GROESSEN = {"DB-Marge", "EBIT-Marge", "Materialquote", "Personalquote"}


def zelle(groesse, wert):
    return prozent(wert) if groesse in PROZENT_GROESSEN else tsd(wert)


def abw(groesse, ist, plan):
    """Abweichung als Differenz der angezeigten (gerundeten) Werte, damit Ist minus Plan in der Tabelle aufgeht."""
    if groesse in PROZENT_GROESSEN:
        differenz = round(round(ist, 1) - round(plan, 1), 1)
        return vorzeichen(pp(differenz), differenz)
    return s_tsd((t_rund(ist) - t_rund(plan)) * 1000)


def abw_vj(groesse, ist, vj):
    if groesse in PROZENT_GROESSEN:
        return vorzeichen(pp(ist - vj), ist - vj)
    wert = 100 * (ist / vj - 1)
    return vorzeichen(prozent(wert), wert)


# ---------------------------------------------------------------------------
# EBIT-Brücke: Abweichungen den Ereignissen E1 bis E6 zuordnen
# ---------------------------------------------------------------------------

def stueckpreisabweichung(konto, ab_monat, gruppe=None):
    """Ist-Kosten minus Ist-Menge mal Plan-Kosten je Stück. Ergebnis ohne Mengeneffekt."""
    filter_gruppe = "AND k.produktgruppe_id = ?" if gruppe else ""
    sql = f"""
    WITH kosten AS (
        SELECT k.datum, ks.produktgruppe_id,
               SUM(CASE WHEN k.szenario = 'Ist' THEN k.betrag END)  AS ist,
               SUM(CASE WHEN k.szenario = 'Plan' THEN k.betrag END) AS plan
        FROM fakt_kosten k JOIN dim_kostenstelle ks ON ks.kostenstelle_id = k.kostenstelle_id
        WHERE k.konto_id = ? GROUP BY k.datum, ks.produktgruppe_id
    ),
    menge AS (
        SELECT datum, produktgruppe_id,
               SUM(CASE WHEN szenario = 'Ist' THEN menge END)  AS ist,
               SUM(CASE WHEN szenario = 'Plan' THEN menge END) AS plan
        FROM fakt_umsatz GROUP BY datum, produktgruppe_id
    )
    SELECT
        SUM(CASE WHEN k.datum = ? THEN k.ist - m.ist * 1.0 * k.plan / m.plan END) AS monat,
        SUM(k.ist - m.ist * 1.0 * k.plan / m.plan) AS ytd
    FROM kosten k JOIN menge m ON m.datum = k.datum AND m.produktgruppe_id = k.produktgruppe_id
    WHERE k.datum BETWEEN ? AND ? AND k.ist IS NOT NULL {filter_gruppe}
    """
    parameter = [konto, f"{JAHR}-{MONAT:02d}-01", f"{JAHR}-{ab_monat:02d}-01", f"{JAHR}-{MONAT:02d}-01"]
    if gruppe:
        parameter.append(gruppe)
    z = eins(sql, *parameter)
    return -(z["monat"] or 0), -(z["ytd"] or 0)  # Mehrkosten mindern das EBIT


def kostenabweichung(bedingung, ab_monat, bis_monat=MONAT):
    sql = f"""
    SELECT SUM(CASE WHEN szenario = 'Ist' THEN betrag ELSE -betrag END) AS ytd,
           SUM(CASE WHEN datum = ? THEN (CASE WHEN szenario = 'Ist' THEN betrag ELSE -betrag END) END) AS monat
    FROM fakt_kosten
    WHERE szenario IN ('Ist', 'Plan') AND datum BETWEEN ? AND ? AND {bedingung}
    """
    z = eins(sql, f"{JAHR}-{MONAT:02d}-01", f"{JAHR}-{ab_monat:02d}-01", f"{JAHR}-{bis_monat:02d}-01")
    return -(z["monat"] or 0), -(z["ytd"] or 0)


e1 = stueckpreisabweichung(5000, 4)
# Personal: Satzeffekt (Tarif) und Mengeneffekt (Köpfe) getrennt, je Kostenstelle und Monat.
# Mengeneffekt = (Ist-Köpfe minus Plan-Köpfe) mal Plan-Kosten je Kopf.
# Satzeffekt = Ist-Kosten minus Ist-Köpfe mal Plan-Kosten je Kopf. E2 ist der Satzeffekt ab Mai.
personal = eins("""
    WITH k AS (
        SELECT datum, kostenstelle_id,
               SUM(CASE WHEN szenario = 'Ist' THEN betrag END)  AS ist,
               SUM(CASE WHEN szenario = 'Plan' THEN betrag END) AS plan
        FROM fakt_kosten WHERE konto_id = 6000 GROUP BY datum, kostenstelle_id
    ),
    m AS (
        SELECT datum, kostenstelle_id,
               SUM(CASE WHEN szenario = 'Ist' THEN anzahl_mitarbeitende END)  AS ist,
               SUM(CASE WHEN szenario = 'Plan' THEN anzahl_mitarbeitende END) AS plan
        FROM fakt_personal GROUP BY datum, kostenstelle_id
    ),
    z AS (
        SELECT k.datum,
               (m.ist - m.plan) * 1.0 * k.plan / m.plan AS menge,
               k.ist - m.ist * 1.0 * k.plan / m.plan    AS satz
        FROM k JOIN m ON m.datum = k.datum AND m.kostenstelle_id = k.kostenstelle_id
        WHERE k.datum BETWEEN ? AND ? AND k.ist IS NOT NULL
    )
    SELECT SUM(CASE WHEN datum = ? THEN satz END)   AS satz_monat,
           SUM(CASE WHEN datum >= ? THEN satz END)  AS satz_ab_mai,
           SUM(CASE WHEN datum = ? THEN menge END)  AS menge_monat,
           SUM(menge)                               AS menge_ytd
    FROM z""", f"{JAHR}-01-01", f"{JAHR}-{MONAT:02d}-01", f"{JAHR}-{MONAT:02d}-01", f"{JAHR}-05-01",
    f"{JAHR}-{MONAT:02d}-01")
e2 = (-personal["satz_monat"], -personal["satz_ab_mai"])
personal_menge = (-personal["menge_monat"], -personal["menge_ytd"])
# E3: entgangene Menge von Kunde 01 mal Plan-DB I je Stück Baugruppen im August.
# Nicht die ganze DB-Abweichung der Baugruppen im August, denn darin stecken auch E1 und E5.
e3_menge, e3_umsatz = eins("""
    SELECT SUM(CASE WHEN szenario = 'Plan' THEN menge ELSE -menge END),
           SUM(CASE WHEN szenario = 'Plan' THEN umsatz ELSE -umsatz END)
    FROM fakt_umsatz WHERE datum = ? AND kunde_id = 'K01' AND produktgruppe_id = 2
    AND szenario IN ('Ist', 'Plan')""", f"{JAHR}-08-01")
plan_db_je_stueck = eins("""
    SELECT d.db1 * 1.0 / (SELECT SUM(menge) FROM fakt_umsatz
                          WHERE datum = d.datum AND produktgruppe_id = 2 AND szenario = 'Plan')
    FROM v_deckungsbeitrag d WHERE d.jahr = ? AND d.monat = 8 AND d.produktgruppe_id = 2
    AND d.szenario = 'Plan'""", JAHR)[0]
e3 = (0, -e3_menge * plan_db_je_stueck)
e4 = tuple(eins("""SELECT SUM(CASE WHEN monat = ? THEN preisabweichung END),
                          SUM(preisabweichung)
                   FROM v_abweichungen_gruppe WHERE jahr = ? AND monat BETWEEN 7 AND ?
                   AND produktgruppe_id = 3""", MONAT, JAHR, MONAT))
e5 = stueckpreisabweichung(5100, 3)
e6 = kostenabweichung("kostenstelle_id = 220 AND konto_id = 7100", 6, 6)
e6 = (0, e6[1])

EREIGNISSE = [
    ("E1", "Aluminium seit April rund 12 % teurer", "Material alle Produktgruppen", "dauerhaft", e1),
    ("E6", "Ungeplante Maschinenreparatur im Juni", "Instandhaltung (Kostenstelle 220)", "einmalig", e6),
    ("E2", "Tarifabschluss ab Mai höher als geplant (Satzeffekt)", "Personal alle Kostenstellen", "dauerhaft", e2),
    ("", "Mehr Köpfe als geplant (Mengeneffekt Personal)", "Personal alle Kostenstellen", "laufend",
     personal_menge),
    ("E3", "Kunde 01 verschiebt Baugruppen-Auftrag aus August", "DB I Baugruppen",
     "verschoben nach 2027", e3),
    ("E4", "Preiserhöhung Ersatzteile seit Juli", "Preisabweichung Ersatzteile", "dauerhaft", e4),
    ("E5", "Energie seit März günstiger", "Energie Fertigung", "dauerhaft", e5),
]
wert = {nr: w for nr, _, _, _, w in EREIGNISSE}

luecke = (monat["Ist"]["EBIT"] - monat["Plan"]["EBIT"], ytd["Ist"]["EBIT"] - ytd["Plan"]["EBIT"])
summe_ereignisse = tuple(sum(w[i] for w in wert.values()) for i in (0, 1))
sonstige = tuple(luecke[i] - summe_ereignisse[i] for i in (0, 1))

# Bereinigtes EBIT: nur ohne E6 (einmalig). E3 ist normales Geschäftsrisiko und wird nicht bereinigt.
ebit_bereinigt = ytd["Ist"]["EBIT"] - wert["E6"][1]
marge_bereinigt = 100 * ebit_bereinigt / ytd["Ist"]["Umsatz"]
struktur_brutto = wert["E1"][1] + wert["E2"][1]
struktur_netto = struktur_brutto + wert["E4"][1] + wert["E5"][1]

# ---------------------------------------------------------------------------
# Grundlagen für die Maßnahmen
# ---------------------------------------------------------------------------

grosskunden_anteil = {r["produktgruppe_id"]: r["anteil"] for r in con.execute("""
    SELECT u.produktgruppe_id,
           1.0 * SUM(CASE WHEN k.ist_grosskunde = 1 THEN u.umsatz ELSE 0 END) / SUM(u.umsatz) AS anteil
    FROM fakt_umsatz u JOIN dim_kunde k ON k.kunde_id = u.kunde_id
    WHERE u.szenario = 'Ist' AND u.datum LIKE ? GROUP BY u.produktgruppe_id""", (f"{JAHR}-%",))}
e1_gruppe_monat = {g: stueckpreisabweichung(5000, 4, g)[0] for g in (1, 2, 3)}
e1_monat_gedeckt = sum(e1_gruppe_monat[g] * grosskunden_anteil[g] for g in e1_gruppe_monat)
e1_monat_offen = sum(e1_gruppe_monat.values()) - e1_monat_gedeckt
anteil_offen = 100 * e1_monat_offen / sum(e1_gruppe_monat.values())
klausel_jahr = -e1_monat_gedeckt * sum(SAISON.values())        # Entlastung 2027 bei voller Weitergabe
klausel_von = klausel_jahr * 0.5                               # Spanne: 50 bis 100 % Weitergabe
zuschlag_dezember = -e1_monat_offen * SAISON[12]               # Obergrenze Zuschlag im Dezember
e2_jahr = wert["E2"][0] * 12                                   # Personal ohne Saison
kosten_je_stelle_jahr = 12 * eins("""
    SELECT SUM(k.betrag) * 1.0 / (SELECT SUM(anzahl_mitarbeitende) FROM fakt_personal
                                  WHERE datum = k.datum AND szenario = 'Ist')
    FROM fakt_kosten k WHERE k.datum = ? AND k.szenario = 'Ist' AND k.konto_id = 6000""",
    f"{JAHR}-{MONAT:02d}-01")[0]

# ---------------------------------------------------------------------------
# Forecast Jahresende und Szenarien (gleiche Rechnung wie im Excel-Blatt Forecast)
# ---------------------------------------------------------------------------

jahr_plan = eins("SELECT SUM(umsatz) AS u, SUM(ebit) AS e FROM v_kpi WHERE jahr = ? AND szenario = 'Plan'", JAHR)
ist_jahr = eins("SELECT SUM(umsatz) AS u, SUM(ebit) AS e FROM v_kpi WHERE jahr = ? AND szenario = 'Ist'", JAHR)
fc_u = eins("SELECT SUM(umsatz) FROM fakt_umsatz WHERE szenario = 'Forecast'")[0]
fc_k = {r["gruppe"]: r["betrag"] for r in con.execute("""
    SELECT CASE WHEN ko.variabel_oder_fix = 'fix' THEN 'fix' ELSE ko.kontogruppe END AS gruppe,
           SUM(k.betrag) AS betrag
    FROM fakt_kosten k JOIN dim_konto ko ON ko.konto_id = k.konto_id
    WHERE k.szenario = 'Forecast' GROUP BY 1""")}
szenario_werte = {}
for name, (uf, mf) in SZENARIEN.items():
    u = ist_jahr["u"] + fc_u * uf
    e = ist_jahr["e"] + fc_u * uf - fc_k["Material"] * uf * mf - fc_k["Energie"] * uf - fc_k["fix"]
    szenario_werte[name] = (u, e)
fc_monat = {m: kpi_monat("Forecast", JAHR, m)["ebit"] for m in (11, 12)}
plan_dezember = kpi_monat("Plan", JAHR, 12)["ebit"]

# Stichprobe für den Abgleich mit SQL und Excel (nur Prüfprotokoll)
stichprobe = {m: kpi_monat("Ist", JAHR, m) for m in STICHPROBE}

# ---------------------------------------------------------------------------
# Texte
# ---------------------------------------------------------------------------

m_ist, m_plan = monat["Ist"], monat["Plan"]
y_ist, y_plan, y_vj = ytd["Ist"], ytd["Plan"], ytd["Vorjahr"]
abw_u_m = 100 * (m_ist["Umsatz"] / m_plan["Umsatz"] - 1)
abw_e_m = 100 * (m_ist["EBIT"] / m_plan["EBIT"] - 1)
vj_u = 100 * (y_ist["Umsatz"] / y_vj["Umsatz"] - 1)
vj_e = 100 * (y_ist["EBIT"] / y_vj["EBIT"] - 1)
plan_vj_u = 100 * (y_plan["Umsatz"] / y_vj["Umsatz"] - 1)
basis_u, basis_e = szenario_werte["Basis"]
# Forecast nach Maßnahmen (nur was im November und Dezember wirkt), mit ausdrücklichen Annahmen:
# Nr. 1 Aluminiumzuschlag bringt die Hälfte der Obergrenze, Nr. 3 Kunde 01 nimmt 20 % des Auftrags im Dezember.
# Spanne: Maßnahmen wirken nicht (= Basis), erwartet, oder voll.
MASSNAHMEN_FAELLE = {"erwartet": (0.5, 0.2), "voll": (1.0, 0.5)}  # (Anteil Zuschlag, Anteil Teillieferung)
nach = {}
for fall, (a_zuschlag, a_teil) in MASSNAHMEN_FAELLE.items():
    m1 = a_zuschlag * zuschlag_dezember
    m3 = a_teil * -wert["E3"][1]
    nach[fall] = {"m1": m1, "m3": m3, "u": basis_u + m1 + a_teil * e3_umsatz, "e": basis_e + m1 + m3}
ANTEIL_ZUSCHLAG, ANTEIL_TEILLIEFERUNG = MASSNAHMEN_FAELLE["erwartet"]
massnahme_1, massnahme_3 = nach["erwartet"]["m1"], nach["erwartet"]["m3"]
nach_u, nach_e = nach["erwartet"]["u"], nach["erwartet"]["e"]


def mit_vz(wert, stellen=1):
    return vorzeichen(prozent(wert, stellen), wert)


kernaussagen = [
    (f"Umsatz wächst, EBIT sinkt. Von Januar bis Oktober steigt der Umsatz gegen Vorjahr "
     f"um {prozent(vj_u)} auf {mio(y_ist['Umsatz'])}, das EBIT fällt um {prozent(abs(vj_e), 0)} auf "
     f"{mio(y_ist['EBIT'])}. Das Umsatzwachstum war weitgehend geplant (Plan {mit_vz(plan_vj_u)} durch "
     f"{prozent(100 * annahmen[('Mengenwachstum', '')], 0)} mehr Menge und "
     f"{prozent(100 * annahmen[('Preissteigerung', '')], 0)} höhere Preise)."),
    (f"Gegen Plan fehlen bis Oktober {mio(abs(luecke[1]))} EBIT. Die EBIT-Marge liegt bei "
     f"{prozent(y_ist['EBIT-Marge'])} statt {prozent(y_plan['EBIT-Marge'])} (Vorjahr "
     f"{prozent(y_vj['EBIT-Marge'])}). Im Oktober liegt der Umsatz {prozent(abs(abw_u_m))} {'über' if abw_u_m >= 0 else 'unter'} Plan, das EBIT "
     f"mit {tsd(m_ist['EBIT'])} um {prozent(abs(abw_e_m), 0)} darunter."),
    (f"Bereinigt um die Reparatur (E6, einmalig) liegt das EBIT bei {mio(ebit_bereinigt)} (Marge "
     f"{prozent(marge_bereinigt)}). Der verschobene Auftrag (E3, {tsd(abs(wert['E3'][1]))}) ist normales "
     f"Geschäftsrisiko und bleibt im Ergebnis, er verschiebt sich ins Jahr 2027. Dauerhaft belasten Aluminium und "
     f"Tarif (E1, E2) mit {mio(abs(struktur_brutto))} brutto. Ersatzteilpreise und Energie (E4, E5) gleichen "
     f"davon {mio(abs(struktur_netto - struktur_brutto))} aus, netto bleiben {mio(abs(struktur_netto))}."),
    (f"Zum Jahresende erwarten wir im Szenario Basis ein EBIT von {mio(basis_e)}, geplant waren "
     f"{mio(jahr_plan['e'])}. Die Maßnahmen für November und Dezember bringen je nach Erfolg 0 bis "
     f"{s_tsd(nach['voll']['e'] - basis_e)}, erwartet {s_tsd(nach_e - basis_e)}. Die Szenarien reichen von "
     f"{mio(szenario_werte['Schlecht'][1])} bis {mio(szenario_werte['Gut'][1])} vor Maßnahmen."),
]

KPI_ZEILEN = ["Umsatz", "DB I", "DB-Marge", "EBIT", "EBIT-Marge", "Materialquote", "Personalquote",
              "Umsatz je Kopf p. a."]
kpi_tabelle = [["Kennzahl", "Okt. Ist", "Okt. Plan", "Abw. Plan", "Okt. VJ",
                "YTD Ist", "YTD Plan", "Abw. Plan", "YTD VJ", "Abw. VJ"]]
for g in KPI_ZEILEN:
    kpi_tabelle.append([
        g,
        zelle(g, monat["Ist"][g]), zelle(g, monat["Plan"][g]), abw(g, monat["Ist"][g], monat["Plan"][g]),
        zelle(g, monat["Vorjahr"][g]),
        zelle(g, ytd["Ist"][g]), zelle(g, ytd["Plan"][g]), abw(g, ytd["Ist"][g], ytd["Plan"][g]),
        zelle(g, ytd["Vorjahr"][g]), abw_vj(g, ytd["Ist"][g], ytd["Vorjahr"][g]),
    ])
kpi_fussnote = ("Pp. = Prozentpunkte, VJ = Vorjahr. Umsatz je Kopf p. a. = Umsatz je Mitarbeitendem "
                "(Köpfe, nicht Vollzeitstellen), auf zwölf Monate hochgerechnet.")

bruecke = [["Nr.", "Ursache", "Wirkung auf", "Einordnung", "Oktober", "YTD"],
           ["", "EBIT Plan", "", "", tsd(m_plan["EBIT"]), tsd(y_plan["EBIT"])]]
for nr, ursache, wirkung, art, (w_m, w_y) in EREIGNISSE:
    bruecke.append([nr, ursache, wirkung, art, s_tsd(w_m), s_tsd(w_y)])
# Angezeigte Sonstige Effekte: gerundetes EBIT Ist minus gerundetes EBIT Plan minus Summe der gerundeten
# Einzelzeilen. So ergeben die angezeigten Zeilen genau das angezeigte EBIT Ist. Die Rechnung bleibt gleich.
sonstige_anzeige = tuple(
    t_rund((m_ist if i == 0 else y_ist)["EBIT"]) - t_rund((m_plan if i == 0 else y_plan)["EBIT"])
    - sum(t_rund(w[i]) for w in wert.values())
    for i in (0, 1))
bruecke.append(["", "Sonstige Effekte (Menge, kleinere Abweichungen)", "Kosten und Umsatz", "laufend",
                s_tsd(sonstige_anzeige[0] * 1000), s_tsd(sonstige_anzeige[1] * 1000)])
bruecke.append(["", "EBIT Ist", "", "", tsd(m_ist["EBIT"]), tsd(y_ist["EBIT"])])
bruecke_fussnote = ("E1 und E5 sind je Stück gerechnet (Ist-Kosten minus Ist-Menge mal Plan-Kosten je Stück). "
                    "Mengeneffekte auf die Kosten und zufällige Schwankungen stehen deshalb unter "
                    "Sonstige Effekte. E3 ist die entgangene Menge von Kunde 01 mal Plan-DB I je Stück. Personal ist "
                    "in Satz (Tarif, E2) und Menge (Köpfe) getrennt. "
                    "Die Brücke schließt damit genau auf das EBIT Ist. Werte in T€ gerundet, die "
                    "Rundungsdifferenz steht unter Sonstige Effekte.")

fc_satz = (f"Ist Januar bis Oktober plus Forecast November und Dezember. Im Forecast laufen E1, E2, E4 und E5 "
           f"weiter, E3 und E6 nicht. Der November bringt voraussichtlich {s_tsd(fc_monat[11])} EBIT, der "
           f"Dezember {s_tsd(fc_monat[12])}: Im Dezember läuft die Fertigung mit "
           f"{prozent(100 * SAISON[12], 0)} der Menge bei gleichen Fixkosten. Auch der Plan sieht für Dezember "
           f"einen Verlust vor ({s_tsd(plan_dezember)}).")

sz_tabelle = [["Szenario", "Umsatzfaktor", "Materialfaktor", "Umsatz 2026", "EBIT 2026", "EBIT gegen Plan",
               "EBIT-Marge"]]
for name, (uf, mf) in SZENARIEN.items():
    u, e = szenario_werte[name]
    sz_tabelle.append([name, deutsch(f"{uf:.2f}"), deutsch(f"{mf:.2f}"), mio(u), mio(e),
                       vorzeichen(mio(e - jahr_plan["e"]), e - jahr_plan["e"]), prozent(100 * e / u)])
    if name == "Basis":
        # Eine Zeile mit beiden Fällen, in T€, damit der Unterschied sichtbar bleibt
        fe, fv = nach["erwartet"], nach["voll"]
        umsatz_erwartet = deutsch(f"{fe['u'] / 1e6:,.1f}")
        sz_tabelle.append(["Basis mit Maßnahmen (erwartet / voll)", "", "",
                           f"{umsatz_erwartet} / {mio(fv['u'])}",
                           f"{tsd(fe['e'])} / {tsd(fv['e'])}",
                           f"{s_tsd(fe['e'] - jahr_plan['e'])} / {s_tsd(fv['e'] - jahr_plan['e'])}",
                           f"{prozent(100 * fe['e'] / fe['u'])} / {prozent(100 * fv['e'] / fv['u'])}"])
sz_tabelle.append(["Plan", "", "", mio(jahr_plan["u"]), mio(jahr_plan["e"]), "",
                   prozent(100 * jahr_plan["e"] / jahr_plan["u"])])
sz_fussnote = ("Die Faktoren wirken nur auf November und Dezember (Umsatz, Material, Energie). Maßnahmen Nr. 1 und 3: "
               + ", ".join(
                   f"{fall} = Aluminiumzuschlag mit {prozent(100 * MASSNAHMEN_FAELLE[fall][0], 0)} der Obergrenze "
                   f"({s_tsd(nach[fall]['m1'])}) und Teillieferung an Kunde 01 mit "
                   f"{prozent(100 * MASSNAHMEN_FAELLE[fall][1], 0)} des Auftrags ({s_tsd(nach[fall]['m3'])})"
                   for fall in MASSNAHMEN_FAELLE)
               + ". Ohne Wirkung gilt die Zeile Basis. Alles Annahmen, noch nichts vereinbart.")

massnahmen = [
    ["Nr.", "Maßnahme", "EBIT-Wirkung", "Verantwortlich", "Termin"],
    ["1", "Aluminiumzuschlag auf alle Neu- und Spotaufträge ohne Preisgleitklausel (E1)",
     f"bis {s_tsd(zuschlag_dezember)} im Dezember (Obergrenze)", "Leitung Vertrieb", "ab 01.12.2026"],
    ["2", "Frei werdende Stellen außerhalb der Fertigung nur nach Freigabe nachbesetzen (E2)",
     f"je nicht besetzte Stelle rund {s_tsd(kosten_je_stelle_jahr)} p. a.", "Geschäftsführung",
     "ab 01.12.2026"],
    ["3", "Kunde 01 fragen, ob ein Teil des verschobenen Auftrags im Dezember geliefert werden kann. Kapazität ist frei, "
          f"der Dezember läuft mit {prozent(100 * SAISON[12], 0)} der Menge (E3)",
     f"je 10 % der Menge rund {s_tsd(-wert['E3'][1] / 10)} in 2026", "Leitung Vertrieb Inland", "Anfrage bis 27.11.2026"],
    ["4", f"Preisgleitklausel Aluminium mit den drei Großkunden. Sie decken nur "
          f"{prozent(100 * grosskunden_anteil[1], 0)} des Umsatzes mit Präzisionsteilen und "
          f"{prozent(100 * grosskunden_anteil[2], 0)} mit Baugruppen, rund {prozent(anteil_offen, 0)} der "
          f"Aluminium-Mehrkosten bleiben offen (E1)",
     f"{s_tsd(klausel_von)} bis {s_tsd(klausel_jahr)} p. a. ab 2027 (50 bis 100 % Weitergabe)", "Leitung Vertrieb mit Leitung Einkauf",
     "verhandelt bis 31.12.2026, gültig ab 01.01.2027"],
    ["5", "Neuen Tarif in den Plan 2027 übernehmen, Mehrarbeit gegen Neueinstellungen rechnen (E2)",
     f"keine Entlastung, Plan wird realistisch ({s_tsd(e2_jahr)} p. a. gegen alten Tarif)",
     "Leitung Finanzen und Controlling", "Planfreigabe 15.12.2026"],
    ["6", "Liefertermin für den verschobenen Auftrag von Kunde 01 im ersten Quartal 2027 schriftlich bestätigen "
          "lassen (E3)",
     f"{s_tsd(-wert['E3'][1])} DB I in 2027 (abzüglich Teillieferung aus Nr. 3)", "Leitung Vertrieb Inland",
     "bis 15.12.2026"],
]

# Ausgewählte Monate (Januar, Juni, Oktober) aus v_kpi, damit Bericht, SQL und Excel für drei Monate vergleichbar sind
monate_tabelle = [["Monat", "Umsatz Ist", "Umsatz Plan", "DB I Ist", "DB I Plan", "EBIT Ist", "EBIT Plan"]]
for m, name in STICHPROBE.items():
    ist_m, plan_m = stichprobe[m], kpi_monat("Plan", JAHR, m)
    monate_tabelle.append([name, tsd(ist_m["umsatz"]), tsd(plan_m["umsatz"]), tsd(ist_m["db1"]), tsd(plan_m["db1"]),
                           tsd(ist_m["ebit"]), tsd(plan_m["ebit"])])
# ---------------------------------------------------------------------------
# PDF
# ---------------------------------------------------------------------------

DUNKEL =colors.HexColor("#1F3864")
st_titel = ParagraphStyle("titel", fontName="Helvetica-Bold", fontSize=14, leading=17, textColor=DUNKEL)
st_unter = ParagraphStyle("unter", fontName="Helvetica", fontSize=7.4, leading=9.2,
                          textColor=colors.HexColor("#595959"))
st_h = ParagraphStyle("h", fontName="Helvetica-Bold", fontSize=9.8, leading=12, textColor=DUNKEL,
                      spaceBefore=3, spaceAfter=1.5)
st_text = ParagraphStyle("text", fontName="Helvetica", fontSize=8.0, leading=9.5, spaceAfter=0.5)
st_zelle = ParagraphStyle("zelle", fontName="Helvetica", fontSize=6.9, leading=8.1)
GROESSE = 6.9


def tabelle(daten, breiten, rechts_ab=1, umbruch=(), fett_zeilen=(), farbe_ab=None):
    zeilen = []
    for i, z in enumerate(daten):
        zeilen.append([Paragraph(str(w), st_zelle) if (j in umbruch and i > 0) else w for j, w in enumerate(z)])
    t = Table(zeilen, colWidths=breiten, repeatRows=1)
    stil = [
        ("FONT", (0, 0), (-1, -1), "Helvetica", GROESSE),
        ("FONT", (0, 0), (-1, 0), "Helvetica-Bold", GROESSE),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9E1F2")),
        ("LINEBELOW", (0, 0), (-1, -1), 0.3, colors.HexColor("#BFBFBF")),
        ("ALIGN", (rechts_ab, 0), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 1.0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 1.0),
    ]
    for i in fett_zeilen:
        stil += [("FONT", (0, i), (-1, i), "Helvetica-Bold", GROESSE),
                 ("BACKGROUND", (0, i), (-1, i), colors.HexColor("#F2F2F2"))]
    for i, z in enumerate(daten[1:], start=1):
        for j, w in enumerate(z):
            if farbe_ab is not None and j < farbe_ab:
                continue
            if isinstance(w, str) and (w.startswith("-") or w.startswith("+")):
                farbe = "#C00000" if w.startswith("-") else "#548235"
                stil.append(("TEXTCOLOR", (j, i), (j, i), colors.HexColor(farbe)))
    t.setStyle(TableStyle(stil))
    return t


# Bei Kosten ist ein Plus schlecht. Die Materialquote und Personalquote deshalb umgekehrt färben.
def kpi_tabelle_pdf():
    t = tabelle(kpi_tabelle, [2.75 * cm] + [1.67 * cm] * 9)
    for i, z in enumerate(kpi_tabelle[1:], start=1):
        if z[0] in ("Materialquote", "Personalquote"):
            for j in (3, 7, 9):
                farbe = "#548235" if z[j].startswith("-") else "#C00000"
                t.setStyle(TableStyle([("TEXTCOLOR", (j, i), (j, i), colors.HexColor(farbe))]))
    return t


inhalt = [
    Paragraph("Musterwerk Leinetal GmbH (fiktiv) · Monatsbericht Oktober 2026", st_titel),
    Paragraph("An die Geschäftsführung. Controlling, Stand Monatsabschluss Oktober 2026. "
              "Alle Daten sind fiktiv und mit Python erzeugt.", st_unter),
    Paragraph("Kernaussagen", st_h),
]
inhalt += [Paragraph(f"{i}. {s}", st_text) for i, s in enumerate(kernaussagen, start=1)]
inhalt += [Paragraph("Kennzahlen", st_h), kpi_tabelle_pdf(), Spacer(1, 1.5), Paragraph(kpi_fussnote, st_unter),
           Paragraph("Ausgewählte Monate (Ist gegen Plan)", st_h),
           tabelle(monate_tabelle, [2.75 * cm] + [2.4 * cm] * 6, farbe_ab=99),
           Paragraph("EBIT-Brücke Plan zu Ist", st_h),
           tabelle(bruecke, [0.8 * cm, 6.4 * cm, 4.6 * cm, 2.6 * cm, 1.7 * cm, 1.7 * cm],
                   rechts_ab=4, fett_zeilen=(1, len(bruecke) - 1), farbe_ab=4),
           Spacer(1, 1.5), Paragraph(bruecke_fussnote, st_unter),
           Paragraph("Forecast Jahresende und Szenarien", st_h), Paragraph(fc_satz, st_text),
           tabelle(sz_tabelle, [2.6 * cm, 2.2 * cm, 2.2 * cm, 2.6 * cm, 2.6 * cm, 2.8 * cm, 2.8 * cm],
                   fett_zeilen=(1,)),
           Spacer(1, 1.5), Paragraph(sz_fussnote, st_unter),
           Paragraph("Maßnahmen", st_h),
           tabelle(massnahmen, [0.7 * cm, 8.3 * cm, 3.3 * cm, 2.5 * cm, 3.0 * cm], rechts_ab=99,
                   umbruch=(1, 2, 3, 4))]

seiten = []
doc = SimpleDocTemplate(str(ZIEL / "Monatsbericht_2026-10.pdf"), pagesize=A4,
                        leftMargin=1.6 * cm, rightMargin=1.6 * cm, topMargin=0.75 * cm, bottomMargin=0.65 * cm,
                        title="Monatsbericht Oktober 2026", author="Controlling (fiktiv)")
doc.build(inhalt, onLaterPages=lambda c, d: seiten.append(d.page))
anzahl_seiten = 1 + len(seiten)

# ---------------------------------------------------------------------------
# Markdown
# ---------------------------------------------------------------------------


def md_tabelle(daten):
    zeilen = ["| " + " | ".join(daten[0]) + " |", "|" + "---|" * len(daten[0])]
    zeilen += ["| " + " | ".join(str(w) for w in z) + " |" for z in daten[1:]]
    return "\n".join(zeilen)


md = [
    "# Musterwerk Leinetal GmbH (fiktiv): Monatsbericht Oktober 2026",
    "",
    "An die Geschäftsführung. Controlling, Stand Monatsabschluss Oktober 2026. "
    "Alle Daten sind fiktiv und mit Python erzeugt.",
    "",
    "## Kernaussagen",
    "",
] + [f"{i}. {s}" for i, s in enumerate(kernaussagen, start=1)] + [
    "",
    "## Kennzahlen",
    "",
    md_tabelle(kpi_tabelle),
    "",
    kpi_fussnote,
    "",
    "## Ausgewählte Monate (Ist gegen Plan)",
    "",
    md_tabelle(monate_tabelle),
    "",
    "## EBIT-Brücke Plan zu Ist",
    "",
    md_tabelle(bruecke),
    "",
    bruecke_fussnote,
    "",
    "## Forecast Jahresende und Szenarien",
    "",
    fc_satz,
    "",
    md_tabelle(sz_tabelle),
    "",
    sz_fussnote,
    "",
    "## Maßnahmen",
    "",
    md_tabelle(massnahmen),
    "",
]
(ZIEL / "Monatsbericht_2026-10.md").write_text("\n".join(md), encoding="utf-8")

# ---------------------------------------------------------------------------
# Prüfprotokoll
# ---------------------------------------------------------------------------

# Preis, Volumen, Mix auf DB-Basis aus sql/09_abweichungen_db.sql (Zeile Gesamt), für die Tabelle im README.
# Die Abfrage liefert Euro. Für die Anzeige in T€ geht die Rundungsdifferenz an die Position mit dem größten Rest.
DB_SQL = BASIS / "sql" / "09_abweichungen_db.sql"
db_abfrage = "\n".join(z for z in DB_SQL.read_text(encoding="utf-8").splitlines() if not z.startswith("."))
db_gesamt = [r for r in con.execute(db_abfrage) if r["produktgruppe"] == "Gesamt"][0]
DB_POSITIONEN = [("Preis", "preis"), ("Volumen", "volumen"), ("Mix", "mix"),
                 ("Variable Kosten je Stück (E1, E5)", "kosten")]
db_anzeige = dict(zip([n for n, _ in DB_POSITIONEN],
                      groesster_rest([db_gesamt[s] for _, s in DB_POSITIONEN], db_gesamt["db_abweichung"])))
db_summe_anzeige = t_rund(db_gesamt["db_abweichung"])


def readme_db_tabelle():
    """Liest die Spalte DB-Basis der Tabelle im README, zum Beispiel 'minus 81 T€'."""
    werte = {}
    for zeile in (BASIS / "README.md").read_text(encoding="utf-8").splitlines():
        teile = [t.strip() for t in zeile.strip().strip("|").split("|")]
        if len(teile) == 3 and (teile[0] in db_anzeige or teile[0] == "Summe"):
            text = teile[2].replace("DB I", "").replace("T€", "").strip()
            zahl = int(text.split()[-1].replace(".", ""))
            werte[teile[0]] = -zahl if text.startswith("minus") else zahl
    return werte


fehler = 0
zeilen = [f"PDF-Seiten: {anzahl_seiten} ({'OK' if anzahl_seiten == 1 else 'FEHLER'})"]
fehler += anzahl_seiten != 1
zeilen.append("Stichprobe für den Abgleich mit SQL und Excel (aus v_kpi, Szenario Ist):")
for m, name in STICHPROBE.items():
    z = stichprobe[m]
    zeilen.append(f"  {name:<8} Umsatz {z['umsatz']:>12,.0f}  DB I {z['db1']:>12,.0f}  EBIT {z['ebit']:>12,.0f}")
zeilen.append("EBIT-Brücke YTD (Plan zu Ist):")
zeilen.append(f"  Plan {y_plan['EBIT']:>12,.0f}")
for nr, ursache, _, art, (w_m, w_y) in EREIGNISSE:
    zeilen.append(f"  {nr}   {w_y:>12,.0f}  {art:<20} {ursache}")
zeilen.append(f"  Rest {sonstige[1]:>12,.0f}  Sonstige Effekte (Menge, kleinere Abweichungen)")
zeilen.append(f"  Ist  {y_ist['EBIT']:>12,.0f}")
for name, i in (("Oktober", 0), ("YTD", 1)):
    probe = (m_plan if i == 0 else y_plan)["EBIT"] + summe_ereignisse[i] + sonstige[i]
    ok = abs(probe - (m_ist if i == 0 else y_ist)["EBIT"]) < 1
    fehler += not ok
    zeilen.append(f"Brücke {name} schließt auf EBIT Ist: {'OK' if ok else 'FEHLER'}")

# Angezeigte Werte: Summe der angezeigten Zeilen gleich angezeigtes EBIT Ist (aus der Tabelle zurückgelesen)
for name, spalte in (("Oktober", 4), ("YTD", 5)):
    angezeigt = [tsd_lesen(z[spalte]) for z in bruecke[1:]]
    summe, ist_angezeigt = sum(angezeigt[:-1]), angezeigt[-1]
    ok = summe == ist_angezeigt
    fehler += not ok
    zeilen.append(f"Brücke {name} angezeigt (T€): " + " ".join(f"{w:+d}" for w in angezeigt[:-1])
                  + f" = {summe}, EBIT Ist angezeigt {ist_angezeigt}: {'OK' if ok else 'FEHLER'}")

# DB-Basis: angezeigte Positionen ergeben die angezeigte Summe, und das README zeigt genau diese Werte
zeilen.append("Preis, Volumen, Mix auf DB-Basis YTD (Euro aus sql/09_abweichungen_db.sql, T€ wie angezeigt):")
for name, spalte in DB_POSITIONEN:
    zeilen.append(f"  {name:<35} {db_gesamt[spalte]:>12,.0f}  {db_anzeige[name]:>+6d} T€")
zeilen.append(f"  {'Summe DB I':<35} {db_gesamt['db_abweichung']:>12,.0f}  {db_summe_anzeige:>+6d} T€")
ok = sum(db_anzeige.values()) == db_summe_anzeige
fehler += not ok
zeilen.append(f"DB-Basis angezeigt (T€): " + " ".join(f"{w:+d}" for w in db_anzeige.values())
              + f" = {sum(db_anzeige.values())}, Summe angezeigt {db_summe_anzeige}: {'OK' if ok else 'FEHLER'}")
readme = readme_db_tabelle()
soll = {**db_anzeige, "Summe": db_summe_anzeige}
ok = readme == soll
fehler += not ok
zeilen.append(f"README-Tabelle DB-Basis gleich den angezeigten Werten: {'OK' if ok else 'FEHLER ' + str(readme)}")


def zahl_lesen(text):
    """Liest eine angezeigte Zahl zurück: T€ als ganze Zahl, Prozent und Pp. mit einer Nachkommastelle."""
    if "T€" in text:
        return tsd_lesen(text)
    roh = text.replace(NB, " ").replace("Pp.", "").replace("%", "").replace("+", "").strip()
    return round(float(roh.replace(".", "").replace(",", ".")), 1)


# Kennzahlentabelle: angezeigte Abweichung gleich angezeigtes Ist minus angezeigter Plan
for name, (s_ist, s_plan, s_abw) in (("Oktober", (1, 2, 3)), ("YTD", (5, 6, 7))):
    falsch = []
    for z in kpi_tabelle[1:]:
        ist, plan, abweichung = (zahl_lesen(z[s]) for s in (s_ist, s_plan, s_abw))
        if round(ist - plan, 1) != abweichung:
            falsch.append(f"{z[0]} ({ist} minus {plan} ist nicht {abweichung})")
    fehler += bool(falsch)
    zeilen.append(f"Kennzahlen {name}: Abweichung gleich Ist minus Plan wie angezeigt, "
                  f"{len(kpi_tabelle) - 1} Zeilen: {'OK' if not falsch else 'FEHLER ' + ', '.join(falsch)}")
ebit_zeile = [z for z in kpi_tabelle if z[0] == "EBIT"][0]
zeilen.append(f"  EBIT YTD: {ebit_zeile[5]} minus {ebit_zeile[6]} = {ebit_zeile[7]}".replace(NB, " "))
zeilen.append(f"Fehler: {fehler}")
text = "\n".join(zeilen)
print(text)
abschnitt_schreiben("Bericht", text)
