-- Musterwerk Leinetal GmbH (fiktiv)
-- Prüfabfragen. Jede Prüfung liefert eine Zeile mit OK oder FEHLER.
-- Toleranz 1 Euro, weil Preise und Umlagen Nachkommastellen haben und Beträge gerundet sind.

WITH
p1 AS (
    SELECT
        (SELECT SUM(umsatz) FROM fakt_umsatz WHERE szenario = 'Plan')     - (SELECT SUM(plan_umsatz) FROM v_soll_ist)     AS d_plan,
        (SELECT SUM(umsatz) FROM fakt_umsatz WHERE szenario = 'Ist')      - (SELECT SUM(ist_umsatz) FROM v_soll_ist)      AS d_ist,
        (SELECT SUM(umsatz) FROM fakt_umsatz WHERE szenario = 'Forecast') - (SELECT SUM(forecast_umsatz) FROM v_soll_ist) AS d_fc
),
p2 AS (
    SELECT MAX(ABS(kontrolle_differenz)) AS max_diff FROM v_abweichungen
),
p3 AS (
    SELECT MAX(ABS(summe)) AS max_diff
    FROM (SELECT datum, szenario, SUM(umlage) AS summe FROM v_bab GROUP BY datum, szenario)
),
p4 AS (
    SELECT ABS((SELECT SUM(endkosten) FROM v_bab) - (SELECT SUM(betrag) FROM fakt_kosten)) AS diff
),
p5 AS (
    SELECT MAX(ABS(k.ebit - (db.summe_db2 - r.restkosten))) AS max_diff
    FROM v_kpi k
    JOIN (SELECT datum, szenario, SUM(db2) AS summe_db2
          FROM v_deckungsbeitrag GROUP BY datum, szenario) db
      ON db.datum = k.datum AND db.szenario = k.szenario
    JOIN (SELECT f.datum, f.szenario, SUM(f.betrag) AS restkosten
          FROM fakt_kosten f
          JOIN dim_kostenstelle ks ON ks.kostenstelle_id = f.kostenstelle_id
          WHERE ks.produktgruppe_id IS NULL AND ks.ist_hilfskostenstelle = 0
          GROUP BY f.datum, f.szenario) r
      ON r.datum = k.datum AND r.szenario = k.szenario
),
p6 AS (
    SELECT ABS((SELECT SUM(umsatz) FROM v_kpi) - (SELECT SUM(umsatz) FROM v_deckungsbeitrag)) AS diff
),
p7 AS (
    SELECT COUNT(*) AS anzahl FROM pragma_foreign_key_check
),
p8 AS (
    SELECT
        (SELECT COUNT(*) FROM fakt_umsatz WHERE szenario = 'Ist' AND datum > '2026-10-01')
      + (SELECT COUNT(*) FROM fakt_kosten WHERE szenario = 'Ist' AND datum > '2026-10-01') AS anzahl
)
SELECT '1 Summe fakt_umsatz gleich Summe v_soll_ist (Plan, Ist, Forecast)' AS pruefung,
       CASE WHEN ABS(d_plan) < 1 AND ABS(d_ist) < 1 AND ABS(d_fc) < 1 THEN 'OK' ELSE 'FEHLER' END AS ergebnis,
       'Differenzen ' || d_plan || ' / ' || d_ist || ' / ' || d_fc AS detail
FROM p1
UNION ALL
SELECT '2 Preis plus Volumen plus Mix gleich Gesamtabweichung',
       CASE WHEN max_diff < 1 THEN 'OK' ELSE 'FEHLER' END,
       'größte Differenz ' || ROUND(max_diff, 6)
FROM p2
UNION ALL
SELECT '3 BAB-Umlage summiert je Monat und Szenario auf null',
       CASE WHEN max_diff < 1 THEN 'OK' ELSE 'FEHLER' END,
       'größte Abweichung von null ' || ROUND(max_diff, 6)
FROM p3
UNION ALL
SELECT '4 Endkosten im BAB gleich gebuchte Kosten',
       CASE WHEN diff < 1 THEN 'OK' ELSE 'FEHLER' END,
       'Differenz ' || ROUND(diff, 6)
FROM p4
UNION ALL
SELECT '5 EBIT gleich Summe DB II minus Kosten 200, 300, 310, 400, 410',
       CASE WHEN max_diff < 1 THEN 'OK' ELSE 'FEHLER' END,
       'größte Differenz ' || ROUND(max_diff, 6)
FROM p5
UNION ALL
SELECT '6 Umsatz in v_kpi gleich Umsatz in v_deckungsbeitrag',
       CASE WHEN diff < 1 THEN 'OK' ELSE 'FEHLER' END,
       'Differenz ' || diff
FROM p6
UNION ALL
SELECT '7 Keine verletzten Fremdschlüssel',
       CASE WHEN anzahl = 0 THEN 'OK' ELSE 'FEHLER' END,
       anzahl || ' Verstöße'
FROM p7
UNION ALL
SELECT '8 Keine Ist-Werte nach Oktober 2026',
       CASE WHEN anzahl = 0 THEN 'OK' ELSE 'FEHLER' END,
       anzahl || ' Zeilen'
FROM p8;
