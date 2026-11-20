-- Musterwerk Leinetal GmbH (fiktiv)
-- Tabellen im Sternschema: fünf Dimensionen und drei Fakten.
-- Datenbank: SQLite. Datumswerte stehen als Text im Format JJJJ-MM-TT (immer der Monatserste).

PRAGMA foreign_keys = ON;

DROP TABLE IF EXISTS fakt_umsatz;
DROP TABLE IF EXISTS fakt_kosten;
DROP TABLE IF EXISTS fakt_personal;
DROP TABLE IF EXISTS dim_datum;
DROP TABLE IF EXISTS dim_produktgruppe;
DROP TABLE IF EXISTS dim_kunde;
DROP TABLE IF EXISTS dim_kostenstelle;
DROP TABLE IF EXISTS dim_konto;

CREATE TABLE dim_datum (
    datum              TEXT    PRIMARY KEY,
    jahr               INTEGER NOT NULL,
    quartal            INTEGER NOT NULL,
    monat              INTEGER NOT NULL,
    monat_name         TEXT    NOT NULL,
    ist_abgeschlossen  INTEGER NOT NULL CHECK (ist_abgeschlossen IN (0, 1))
);

CREATE TABLE dim_produktgruppe (
    produktgruppe_id   INTEGER PRIMARY KEY,
    produktgruppe      TEXT    NOT NULL
);

CREATE TABLE dim_kunde (
    kunde_id           TEXT    PRIMARY KEY,
    kunde              TEXT    NOT NULL,
    region             TEXT    NOT NULL,
    ist_grosskunde     INTEGER NOT NULL CHECK (ist_grosskunde IN (0, 1))
);

CREATE TABLE dim_kostenstelle (
    kostenstelle_id        INTEGER PRIMARY KEY,
    kostenstelle           TEXT    NOT NULL,
    bereich                TEXT    NOT NULL,
    produktgruppe_id       INTEGER REFERENCES dim_produktgruppe (produktgruppe_id),
    ist_hilfskostenstelle  INTEGER NOT NULL CHECK (ist_hilfskostenstelle IN (0, 1))
);

CREATE TABLE dim_konto (
    konto_id           INTEGER PRIMARY KEY,
    konto              TEXT    NOT NULL,
    kontogruppe        TEXT    NOT NULL,
    -- Leer beim Umsatzkonto. Leerer Text ist nur für den CSV-Import erlaubt und wird danach zu NULL.
    variabel_oder_fix  TEXT    CHECK (variabel_oder_fix IN ('variabel', 'fix', ''))
);

CREATE TABLE fakt_umsatz (
    datum              TEXT    NOT NULL REFERENCES dim_datum (datum),
    kunde_id           TEXT    NOT NULL REFERENCES dim_kunde (kunde_id),
    produktgruppe_id   INTEGER NOT NULL REFERENCES dim_produktgruppe (produktgruppe_id),
    szenario           TEXT    NOT NULL CHECK (szenario IN ('Ist', 'Plan', 'Forecast')),
    menge              INTEGER NOT NULL CHECK (menge >= 0),
    preis              REAL    NOT NULL,
    umsatz             INTEGER NOT NULL,
    PRIMARY KEY (datum, kunde_id, produktgruppe_id, szenario)
);

CREATE TABLE fakt_kosten (
    datum              TEXT    NOT NULL REFERENCES dim_datum (datum),
    kostenstelle_id    INTEGER NOT NULL REFERENCES dim_kostenstelle (kostenstelle_id),
    konto_id           INTEGER NOT NULL REFERENCES dim_konto (konto_id),
    szenario           TEXT    NOT NULL CHECK (szenario IN ('Ist', 'Plan', 'Forecast')),
    betrag             INTEGER NOT NULL,
    PRIMARY KEY (datum, kostenstelle_id, konto_id, szenario)
);

CREATE TABLE fakt_personal (
    datum                 TEXT    NOT NULL REFERENCES dim_datum (datum),
    kostenstelle_id       INTEGER NOT NULL REFERENCES dim_kostenstelle (kostenstelle_id),
    szenario              TEXT    NOT NULL CHECK (szenario IN ('Ist', 'Plan', 'Forecast')),
    anzahl_mitarbeitende  INTEGER NOT NULL CHECK (anzahl_mitarbeitende >= 0),
    PRIMARY KEY (datum, kostenstelle_id, szenario)
);
