"""
Baut die SQLite-Datenbank daten/controlling.db auf.

Ablauf:
1. sql/01_tabellen.sql ausführen
2. CSV-Dateien aus daten/roh/ laden (gleicher Inhalt wie sql/02_laden.sql)
3. Views aus sql/03 bis sql/07 anlegen
4. Prüfabfragen aus sql/99_pruefungen.sql ausführen und ins Prüfprotokoll schreiben
"""

import sqlite3
from pathlib import Path

import pandas as pd

from protokoll import abschnitt_schreiben

BASIS = Path(__file__).resolve().parent.parent
SQL = BASIS / "sql"
ROH = BASIS / "daten" / "roh"
DB = BASIS / "daten" / "controlling.db"

TABELLEN = ["dim_datum", "dim_produktgruppe", "dim_kunde", "dim_kostenstelle", "dim_konto",
            "fakt_umsatz", "fakt_kosten", "fakt_personal"]
VIEWS = ["03_soll_ist.sql", "04_deckungsbeitrag.sql", "05_kostenstellen.sql",
         "06_abweichungen.sql", "07_kpi.sql"]

if DB.exists():
    DB.unlink()

con = sqlite3.connect(DB)
con.execute("PRAGMA foreign_keys = ON")
con.executescript((SQL / "01_tabellen.sql").read_text(encoding="utf-8"))

for tabelle in TABELLEN:
    df = pd.read_csv(ROH / f"{tabelle}.csv")
    df = df.astype(object).where(df.notna(), None)
    spalten = ", ".join(df.columns)
    platzhalter = ", ".join("?" for _ in df.columns)
    con.executemany(f"INSERT INTO {tabelle} ({spalten}) VALUES ({platzhalter})",
                    df.values.tolist())
    print(f"{tabelle}: {len(df)} Zeilen geladen")
con.commit()

for datei in VIEWS:
    con.executescript((SQL / datei).read_text(encoding="utf-8"))
    print(f"{datei} ausgeführt")

pruefung = pd.read_sql_query((SQL / "99_pruefungen.sql").read_text(encoding="utf-8"), con)
con.execute("VACUUM")
con.close()

zeilen = ["sql/99_pruefungen.sql gegen daten/controlling.db"]
for _, z in pruefung.iterrows():
    zeilen.append(f"{z['ergebnis']:<8} {z['pruefung']} ({z['detail']})")
fehler = int((pruefung["ergebnis"] != "OK").sum())
zeilen.append(f"Fehler: {fehler}")
text = "\n".join(zeilen)
print(text)
abschnitt_schreiben("SQL", text)
