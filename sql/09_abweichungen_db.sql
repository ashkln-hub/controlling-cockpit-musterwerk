-- Musterwerk Leinetal GmbH (fiktiv)
-- Preis-, Volumen- und Mixabweichung auf Basis Deckungsbeitrag (DB I) statt Umsatz.
-- Ergänzung zu sql/06_abweichungen.sql. Die Mixabweichung dort gewichtet die Produktgruppen nach ihrem
-- Preis. Hier gewichtet sie nach dem Plan-DB I je Stück. So zeigt sie, was eine Verschiebung im
-- Produktmix für das Ergebnis bedeutet, nicht nur für den Umsatz.
--
-- Je Monat und Produktgruppe i:
--   Plan-DB je Stück i     = (Plan-Umsatz i minus Plan-variable Kosten i) geteilt durch Plan-Menge i
--   Plan-DB je Stück Mittel = Plan-DB gesamt geteilt durch Plan-Menge gesamt
--   Preisabweichung        = (Ist-Preis i minus Plan-Preis i) mal Ist-Menge i
--   Volumenabweichung      = (Ist-Menge gesamt minus Plan-Menge gesamt) mal Plan-DB je Stück Mittel
--   Mixabweichung          = (Ist-Anteil i minus Plan-Anteil i) mal Ist-Menge gesamt
--                            mal (Plan-DB je Stück i minus Plan-DB je Stück Mittel)
--   Kostenabweichung       = minus (Ist-variable Kosten i minus Ist-Menge i mal Plan-variable Kosten je Stück i)
-- Kontrolle: Preis plus Volumen plus Mix plus Kosten ergibt die DB-I-Abweichung.
-- Die Kostenabweichung enthält Aluminium (E1) und Energie (E5).
--
-- Die Abfrage liefert ganze Euro, die Summe stimmt dort genau. Die Tabelle im README zeigt T€:
-- Werte gerundet, Rundungsdifferenz auf die Position mit dem größten Rest verteilt.
-- Das rechnet python/03_bericht.py und prüft es im Prüfprotokoll.
-- Eigenständige Abfrage, nicht Teil der Datenbank-Views. Excel und Power BI bleiben unverändert.
-- Ausführen: sqlite3 daten/controlling.db ".read sql/09_abweichungen_db.sql"

.headers on
.mode column

WITH umsatz AS (
    SELECT datum, produktgruppe_id,
           SUM(CASE WHEN szenario = 'Plan' THEN menge END)  AS plan_menge,
           SUM(CASE WHEN szenario = 'Ist' THEN menge END)   AS ist_menge,
           SUM(CASE WHEN szenario = 'Plan' THEN umsatz END) AS plan_umsatz,
           SUM(CASE WHEN szenario = 'Ist' THEN umsatz END)  AS ist_umsatz
    FROM fakt_umsatz
    GROUP BY datum, produktgruppe_id
),
variabel AS (
    SELECT k.datum, ks.produktgruppe_id,
           SUM(CASE WHEN k.szenario = 'Plan' THEN k.betrag END) AS plan_var,
           SUM(CASE WHEN k.szenario = 'Ist' THEN k.betrag END)  AS ist_var
    FROM fakt_kosten k
    JOIN dim_konto ko        ON ko.konto_id = k.konto_id
    JOIN dim_kostenstelle ks ON ks.kostenstelle_id = k.kostenstelle_id
    WHERE ko.variabel_oder_fix = 'variabel'
    GROUP BY k.datum, ks.produktgruppe_id
),
basis AS (
    SELECT u.*, v.plan_var, v.ist_var,
           1.0 * u.plan_umsatz / u.plan_menge                         AS plan_preis,
           1.0 * u.ist_umsatz / NULLIF(u.ist_menge, 0)                AS ist_preis,
           1.0 * (u.plan_umsatz - v.plan_var) / u.plan_menge          AS plan_db_stueck,
           1.0 * v.plan_var / u.plan_menge                            AS plan_var_stueck,
           SUM(u.plan_menge) OVER (PARTITION BY u.datum)              AS plan_menge_gesamt,
           SUM(u.ist_menge) OVER (PARTITION BY u.datum)               AS ist_menge_gesamt,
           1.0 * SUM(u.plan_umsatz - v.plan_var) OVER (PARTITION BY u.datum)
               / SUM(u.plan_menge) OVER (PARTITION BY u.datum)        AS plan_db_mittel
    FROM umsatz u
    JOIN variabel v ON v.datum = u.datum AND v.produktgruppe_id = u.produktgruppe_id
    WHERE u.ist_menge IS NOT NULL
),
zerlegung AS (
    SELECT b.datum, b.produktgruppe_id,
           COALESCE((b.ist_preis - b.plan_preis) * b.ist_menge, 0)                           AS preis,
           (b.ist_menge - b.plan_menge) * b.plan_db_mittel                                   AS volumen_anteil,
           (1.0 * b.ist_menge / b.ist_menge_gesamt - 1.0 * b.plan_menge / b.plan_menge_gesamt)
               * b.ist_menge_gesamt * (b.plan_db_stueck - b.plan_db_mittel)                  AS mix,
           -(b.ist_var - b.ist_menge * b.plan_var_stueck)                                    AS kosten,
           (b.ist_umsatz - b.ist_var) - (b.plan_umsatz - b.plan_var)                         AS db_abweichung
    FROM basis b
    JOIN dim_datum d ON d.datum = b.datum
    WHERE d.jahr = 2026 AND d.monat <= 10
)
SELECT p.produktgruppe,
       ROUND(SUM(z.preis))          AS preis,
       ROUND(SUM(z.volumen_anteil)) AS volumen,
       ROUND(SUM(z.mix))            AS mix,
       ROUND(SUM(z.kosten))         AS kosten,
       ROUND(SUM(z.db_abweichung))  AS db_abweichung,
       NULL                         AS kontrolle  -- je Gruppe nicht additiv, Kontrolle nur in der Summe
FROM zerlegung z
JOIN dim_produktgruppe p ON p.produktgruppe_id = z.produktgruppe_id
GROUP BY p.produktgruppe_id, p.produktgruppe
UNION ALL
SELECT 'Gesamt',
       ROUND(SUM(preis)), ROUND(SUM(volumen_anteil)), ROUND(SUM(mix)), ROUND(SUM(kosten)),
       ROUND(SUM(db_abweichung)),
       ROUND(SUM(preis + volumen_anteil + mix + kosten - db_abweichung), 2)
FROM zerlegung;
