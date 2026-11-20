-- Musterwerk Leinetal GmbH (fiktiv)
-- Zerlegung der Umsatzabweichung (Ist minus Plan) in Preis, Volumen und Mix.
--
-- Je Produktgruppe i: Plan-Menge, Ist-Menge, Plan-Preis, Ist-Preis (Preis = Umsatz geteilt durch Menge).
-- Plan-Durchschnittspreis = Plan-Umsatz gesamt geteilt durch Plan-Menge gesamt.
--   Preisabweichung   = Summe über i von (Ist-Preis i minus Plan-Preis i) mal Ist-Menge i
--   Volumenabweichung = (Ist-Menge gesamt minus Plan-Menge gesamt) mal Plan-Durchschnittspreis
--   Mixabweichung     = Summe über i von (Ist-Anteil i minus Plan-Anteil i) mal Ist-Menge gesamt
--                       mal (Plan-Preis i minus Plan-Durchschnittspreis)
-- Kontrolle: Preis plus Volumen plus Mix ergibt die Gesamtabweichung.
-- Die Views gelten für alle Monate mit Ist-Werten (2025 und Januar bis Oktober 2026).

DROP VIEW IF EXISTS v_abweichungen_gruppe;

CREATE VIEW v_abweichungen_gruppe AS
WITH gruppe AS (
    SELECT
        datum,
        produktgruppe_id,
        SUM(CASE WHEN szenario = 'Plan' THEN menge END)  AS plan_menge,
        SUM(CASE WHEN szenario = 'Ist' THEN menge END)   AS ist_menge,
        SUM(CASE WHEN szenario = 'Plan' THEN umsatz END) AS plan_umsatz,
        SUM(CASE WHEN szenario = 'Ist' THEN umsatz END)  AS ist_umsatz
    FROM fakt_umsatz
    GROUP BY datum, produktgruppe_id
),
mit_summe AS (
    SELECT
        g.*,
        1.0 * g.plan_umsatz / g.plan_menge                       AS plan_preis,
        1.0 * g.ist_umsatz / NULLIF(g.ist_menge, 0)              AS ist_preis,
        SUM(g.plan_menge) OVER (PARTITION BY g.datum)            AS plan_menge_gesamt,
        SUM(g.ist_menge) OVER (PARTITION BY g.datum)             AS ist_menge_gesamt,
        1.0 * SUM(g.plan_umsatz) OVER (PARTITION BY g.datum)
            / SUM(g.plan_menge) OVER (PARTITION BY g.datum)      AS plan_durchschnittspreis
    FROM gruppe g
    WHERE g.ist_menge IS NOT NULL
)
SELECT
    m.datum,
    d.jahr,
    d.monat,
    m.produktgruppe_id,
    p.produktgruppe,
    m.plan_menge,
    m.ist_menge,
    m.plan_umsatz,
    m.ist_umsatz,
    m.plan_preis,
    m.ist_preis,
    m.plan_durchschnittspreis,
    COALESCE((m.ist_preis - m.plan_preis) * m.ist_menge, 0)                     AS preisabweichung,
    (1.0 * m.ist_menge / m.ist_menge_gesamt - 1.0 * m.plan_menge / m.plan_menge_gesamt)
        * m.ist_menge_gesamt * (m.plan_preis - m.plan_durchschnittspreis)       AS mixabweichung,
    m.ist_umsatz - m.plan_umsatz                                                AS umsatzabweichung,
    m.plan_menge_gesamt,
    m.ist_menge_gesamt
FROM mit_summe m
JOIN dim_datum d ON d.datum = m.datum
JOIN dim_produktgruppe p ON p.produktgruppe_id = m.produktgruppe_id;


DROP VIEW IF EXISTS v_abweichungen;

CREATE VIEW v_abweichungen AS
SELECT
    datum,
    jahr,
    monat,
    SUM(plan_umsatz)                                           AS plan_umsatz,
    SUM(ist_umsatz)                                            AS ist_umsatz,
    SUM(plan_menge)                                            AS plan_menge,
    SUM(ist_menge)                                             AS ist_menge,
    MAX(plan_durchschnittspreis)                               AS plan_durchschnittspreis,
    SUM(preisabweichung)                                       AS preisabweichung,
    (SUM(ist_menge) - SUM(plan_menge)) * MAX(plan_durchschnittspreis) AS volumenabweichung,
    SUM(mixabweichung)                                         AS mixabweichung,
    SUM(ist_umsatz) - SUM(plan_umsatz)                         AS gesamtabweichung,
    SUM(preisabweichung)
      + (SUM(ist_menge) - SUM(plan_menge)) * MAX(plan_durchschnittspreis)
      + SUM(mixabweichung)
      - (SUM(ist_umsatz) - SUM(plan_umsatz))                   AS kontrolle_differenz
FROM v_abweichungen_gruppe
GROUP BY datum, jahr, monat;
