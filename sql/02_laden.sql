-- Musterwerk Leinetal GmbH (fiktiv)
-- CSV-Dateien aus daten/roh/ in die Tabellen laden.
--
-- Ausführen in der SQLite-Kommandozeile aus dem Hauptordner des Projekts:
--   sqlite3 daten/controlling.db
--   .read sql/01_tabellen.sql
--   .read sql/02_laden.sql
--
-- Die Zeilen mit Punkt am Anfang sind Befehle der SQLite-Kommandozeile und keine SQL-Anweisungen.
-- Sie stehen deshalb ohne Semikolon. Die Option --skip 1 überspringt die Kopfzeile.
-- Ohne Kommandozeile lädt python/05_datenbank_aufbauen.py dieselben Dateien.

-- Fremdschlüssel beim Laden kurz ausschalten. Leere Felder kommen als leerer Text an
-- und würden sonst die Prüfung auf dim_produktgruppe verletzen. Danach wird geprüft.
PRAGMA foreign_keys = OFF;

.mode csv
.import --skip 1 daten/roh/dim_datum.csv dim_datum
.import --skip 1 daten/roh/dim_produktgruppe.csv dim_produktgruppe
.import --skip 1 daten/roh/dim_kunde.csv dim_kunde
.import --skip 1 daten/roh/dim_kostenstelle.csv dim_kostenstelle
.import --skip 1 daten/roh/dim_konto.csv dim_konto
.import --skip 1 daten/roh/fakt_umsatz.csv fakt_umsatz
.import --skip 1 daten/roh/fakt_kosten.csv fakt_kosten
.import --skip 1 daten/roh/fakt_personal.csv fakt_personal
.mode list

-- Leere Felder kommen beim Import als leerer Text an. Für saubere Abfragen werden sie zu NULL.
UPDATE dim_kostenstelle SET produktgruppe_id = NULL WHERE produktgruppe_id = '';
UPDATE dim_konto SET variabel_oder_fix = NULL WHERE variabel_oder_fix = '';

PRAGMA foreign_keys = ON;

-- Ergebnis muss leer sein, sonst verweist ein Datensatz auf einen fehlenden Schlüssel.
PRAGMA foreign_key_check;

-- Kontrolle der Zeilenzahlen
SELECT 'fakt_umsatz' AS tabelle, COUNT(*) AS zeilen FROM fakt_umsatz
UNION ALL SELECT 'fakt_kosten', COUNT(*) FROM fakt_kosten
UNION ALL SELECT 'fakt_personal', COUNT(*) FROM fakt_personal;

-- Variante für PostgreSQL (Pfade anpassen, psql-Befehl \copy):
-- \copy dim_datum FROM 'daten/roh/dim_datum.csv' WITH (FORMAT csv, HEADER true, ENCODING 'UTF8');
-- \copy dim_produktgruppe FROM 'daten/roh/dim_produktgruppe.csv' WITH (FORMAT csv, HEADER true, ENCODING 'UTF8');
-- \copy dim_kunde FROM 'daten/roh/dim_kunde.csv' WITH (FORMAT csv, HEADER true, ENCODING 'UTF8');
-- \copy dim_kostenstelle FROM 'daten/roh/dim_kostenstelle.csv' WITH (FORMAT csv, HEADER true, ENCODING 'UTF8');
-- \copy dim_konto FROM 'daten/roh/dim_konto.csv' WITH (FORMAT csv, HEADER true, ENCODING 'UTF8');
-- \copy fakt_umsatz FROM 'daten/roh/fakt_umsatz.csv' WITH (FORMAT csv, HEADER true, ENCODING 'UTF8');
-- \copy fakt_kosten FROM 'daten/roh/fakt_kosten.csv' WITH (FORMAT csv, HEADER true, ENCODING 'UTF8');
-- \copy fakt_personal FROM 'daten/roh/fakt_personal.csv' WITH (FORMAT csv, HEADER true, ENCODING 'UTF8');
-- In PostgreSQL werden leere Felder bei FORMAT csv direkt als NULL geladen.
