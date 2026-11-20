-- Musterwerk Leinetal GmbH (fiktiv)
-- View v_soll_ist: Plan, Ist und Forecast je Monat und Produktgruppe.
-- Abweichung absolut und in Prozent, dazu kumulierte Werte (YTD) über eine Fensterfunktion.
-- Die Ist-Werte gibt es bis Oktober 2026. Danach ist Ist leer und der Forecast gefüllt.

DROP VIEW IF EXISTS v_soll_ist;

CREATE VIEW v_soll_ist AS
WITH monat AS (
    SELECT
        u.datum,
        d.jahr,
        d.monat,
        u.produktgruppe_id,
        p.produktgruppe,
        SUM(CASE WHEN u.szenario = 'Plan' THEN u.umsatz END)     AS plan_umsatz,
        SUM(CASE WHEN u.szenario = 'Ist' THEN u.umsatz END)      AS ist_umsatz,
        SUM(CASE WHEN u.szenario = 'Forecast' THEN u.umsatz END) AS forecast_umsatz
    FROM fakt_umsatz u
    JOIN dim_datum d ON d.datum = u.datum
    JOIN dim_produktgruppe p ON p.produktgruppe_id = u.produktgruppe_id
    GROUP BY u.datum, d.jahr, d.monat, u.produktgruppe_id, p.produktgruppe
),
kumuliert AS (
    SELECT
        m.*,
        SUM(plan_umsatz) OVER (PARTITION BY jahr, produktgruppe_id ORDER BY datum
                               ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW) AS plan_ytd,
        SUM(ist_umsatz) OVER (PARTITION BY jahr, produktgruppe_id ORDER BY datum
                              ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW)  AS ist_ytd_roh,
        SUM(COALESCE(ist_umsatz, forecast_umsatz)) OVER (PARTITION BY jahr, produktgruppe_id ORDER BY datum
                              ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW)  AS ist_forecast_ytd
    FROM monat m
)
SELECT
    datum,
    jahr,
    monat,
    produktgruppe_id,
    produktgruppe,
    plan_umsatz,
    ist_umsatz,
    forecast_umsatz,
    ist_umsatz - plan_umsatz                                         AS abweichung_absolut,
    ROUND(100.0 * (ist_umsatz - plan_umsatz) / plan_umsatz, 2)       AS abweichung_prozent,
    plan_ytd,
    CASE WHEN ist_umsatz IS NOT NULL THEN ist_ytd_roh END            AS ist_ytd,
    CASE WHEN ist_umsatz IS NOT NULL THEN ist_ytd_roh - plan_ytd END AS abweichung_ytd,
    CASE WHEN ist_umsatz IS NOT NULL
         THEN ROUND(100.0 * (ist_ytd_roh - plan_ytd) / plan_ytd, 2) END AS abweichung_ytd_prozent,
    ist_forecast_ytd
FROM kumuliert;
