-- Musterwerk Leinetal GmbH (fiktiv)
-- View v_kpi: Kennzahlen je Monat und Szenario (Plan, Ist, Forecast).
-- EBIT = Umsatz minus alle Kosten. Das ist dasselbe wie die Summe DB II minus Kosten
-- der Kostenstellen 200, 300, 310, 400, 410, weil die Umlage im BAB auf null summiert.
-- Vorjahreswerte kommen immer aus dem Ist des Vorjahres.

DROP VIEW IF EXISTS v_kpi;

CREATE VIEW v_kpi AS
WITH umsatz AS (
    SELECT datum, szenario, SUM(umsatz) AS umsatz
    FROM fakt_umsatz
    GROUP BY datum, szenario
),
kosten AS (
    SELECT
        k.datum,
        k.szenario,
        SUM(k.betrag)                                                          AS gesamtkosten,
        SUM(CASE WHEN ko.variabel_oder_fix = 'variabel' THEN k.betrag ELSE 0 END) AS variable_kosten,
        SUM(CASE WHEN ko.kontogruppe = 'Material' THEN k.betrag ELSE 0 END)    AS materialkosten,
        SUM(CASE WHEN ko.kontogruppe = 'Personal' THEN k.betrag ELSE 0 END)    AS personalkosten
    FROM fakt_kosten k
    JOIN dim_konto ko ON ko.konto_id = k.konto_id
    GROUP BY k.datum, k.szenario
),
personal AS (
    SELECT datum, szenario, SUM(anzahl_mitarbeitende) AS mitarbeitende
    FROM fakt_personal
    GROUP BY datum, szenario
),
basis AS (
    SELECT
        u.datum,
        d.jahr,
        d.monat,
        u.szenario,
        u.umsatz,
        k.variable_kosten,
        u.umsatz - k.variable_kosten AS db1,
        k.materialkosten,
        k.personalkosten,
        k.gesamtkosten,
        u.umsatz - k.gesamtkosten    AS ebit,
        p.mitarbeitende
    FROM umsatz u
    JOIN dim_datum d ON d.datum = u.datum
    JOIN kosten k ON k.datum = u.datum AND k.szenario = u.szenario
    JOIN personal p ON p.datum = u.datum AND p.szenario = u.szenario
)
SELECT
    b.datum,
    b.jahr,
    b.monat,
    b.szenario,
    b.umsatz,
    b.variable_kosten,
    b.db1,
    ROUND(100.0 * b.db1 / b.umsatz, 2)            AS db1_marge_prozent,
    b.materialkosten,
    b.personalkosten,
    b.gesamtkosten,
    b.ebit,
    ROUND(100.0 * b.ebit / b.umsatz, 2)           AS ebit_marge_prozent,
    ROUND(100.0 * b.materialkosten / b.umsatz, 2) AS materialquote_prozent,
    ROUND(100.0 * b.personalkosten / b.umsatz, 2) AS personalquote_prozent,
    b.mitarbeitende,
    ROUND(1.0 * b.umsatz / b.mitarbeitende, 0)    AS umsatz_je_mitarbeitendem,
    -- Hochgerechnet auf ein Jahr. Basis sind Köpfe, nicht Vollzeitstellen.
    ROUND(12.0 * b.umsatz / b.mitarbeitende, 0)   AS umsatz_je_kopf_jahr,
    SUM(b.umsatz) OVER (PARTITION BY b.jahr, b.szenario ORDER BY b.datum) AS umsatz_ytd,
    SUM(b.db1) OVER (PARTITION BY b.jahr, b.szenario ORDER BY b.datum)    AS db1_ytd,
    SUM(b.ebit) OVER (PARTITION BY b.jahr, b.szenario ORDER BY b.datum)   AS ebit_ytd,
    v.umsatz                                      AS umsatz_vorjahr,
    v.db1                                         AS db1_vorjahr,
    v.ebit                                        AS ebit_vorjahr,
    SUM(v.umsatz) OVER (PARTITION BY b.jahr, b.szenario ORDER BY b.datum) AS umsatz_vorjahr_ytd,
    SUM(v.ebit) OVER (PARTITION BY b.jahr, b.szenario ORDER BY b.datum)   AS ebit_vorjahr_ytd
FROM basis b
LEFT JOIN basis v ON v.jahr = b.jahr - 1 AND v.monat = b.monat AND v.szenario = 'Ist';
