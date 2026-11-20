-- Musterwerk Leinetal GmbH (fiktiv)
-- View v_kostenstellen: Kostenstellenbericht mit Plan, Ist und Forecast je Kostenstelle und Kontogruppe.
-- View v_bab: vereinfachter Betriebsabrechnungsbogen mit einer Umlagestufe.

DROP VIEW IF EXISTS v_kostenstellen;

CREATE VIEW v_kostenstellen AS
SELECT
    k.datum,
    d.jahr,
    d.monat,
    k.kostenstelle_id,
    ks.kostenstelle,
    ks.bereich,
    ko.kontogruppe,
    SUM(CASE WHEN k.szenario = 'Plan' THEN k.betrag END)     AS plan,
    SUM(CASE WHEN k.szenario = 'Ist' THEN k.betrag END)      AS ist,
    SUM(CASE WHEN k.szenario = 'Forecast' THEN k.betrag END) AS forecast,
    SUM(CASE WHEN k.szenario = 'Ist' THEN k.betrag END)
      - SUM(CASE WHEN k.szenario = 'Plan' THEN k.betrag END) AS abweichung,
    ROUND(100.0 * (SUM(CASE WHEN k.szenario = 'Ist' THEN k.betrag END)
          - SUM(CASE WHEN k.szenario = 'Plan' THEN k.betrag END))
          / SUM(CASE WHEN k.szenario = 'Plan' THEN k.betrag END), 2) AS abweichung_prozent
FROM fakt_kosten k
JOIN dim_datum d ON d.datum = k.datum
JOIN dim_kostenstelle ks ON ks.kostenstelle_id = k.kostenstelle_id
JOIN dim_konto ko ON ko.konto_id = k.konto_id
GROUP BY k.datum, d.jahr, d.monat, k.kostenstelle_id, ks.kostenstelle, ks.bereich, ko.kontogruppe;


-- BAB mit einer Umlagestufe:
-- Die Hilfskostenstellen 210 Qualitätssicherung und 220 Instandhaltung geben ihre Kosten
-- an die Fertigungskostenstellen 100, 110 und 120 ab.
-- Schlüssel: Anzahl Mitarbeitende der drei Fertigungskostenstellen im selben Monat und Szenario.
-- Spalten:
--   primaerkosten    Kosten, die direkt auf der Kostenstelle gebucht sind
--   umlage_abgabe    abgegebene Kosten (negativ, nur bei 210 und 220)
--   umlage_empfang   erhaltene Kosten, auch Sekundärkosten genannt (nur bei 100, 110, 120)
--   umlage           Summe aus Abgabe und Empfang. Über alle Kostenstellen eines Monats ergibt das null.
--   endkosten        Kosten nach Umlage

DROP VIEW IF EXISTS v_bab;

CREATE VIEW v_bab AS
WITH primaer AS (
    SELECT datum, szenario, kostenstelle_id, SUM(betrag) AS primaerkosten
    FROM fakt_kosten
    GROUP BY datum, szenario, kostenstelle_id
),
hilfskosten AS (
    SELECT p.datum, p.szenario, SUM(p.primaerkosten) AS summe_hilfskosten
    FROM primaer p
    JOIN dim_kostenstelle ks ON ks.kostenstelle_id = p.kostenstelle_id
    WHERE ks.ist_hilfskostenstelle = 1
    GROUP BY p.datum, p.szenario
),
schluessel AS (
    SELECT
        pe.datum,
        pe.szenario,
        pe.kostenstelle_id,
        1.0 * pe.anzahl_mitarbeitende
            / SUM(pe.anzahl_mitarbeitende) OVER (PARTITION BY pe.datum, pe.szenario) AS anteil
    FROM fakt_personal pe
    JOIN dim_kostenstelle ks ON ks.kostenstelle_id = pe.kostenstelle_id
    WHERE ks.produktgruppe_id IS NOT NULL
)
SELECT
    p.datum,
    d.jahr,
    d.monat,
    p.szenario,
    p.kostenstelle_id,
    ks.kostenstelle,
    ks.ist_hilfskostenstelle,
    p.primaerkosten,
    CASE WHEN ks.ist_hilfskostenstelle = 1 THEN -p.primaerkosten ELSE 0 END AS umlage_abgabe,
    COALESCE(s.anteil * h.summe_hilfskosten, 0)                             AS umlage_empfang,
    CASE WHEN ks.ist_hilfskostenstelle = 1 THEN -p.primaerkosten ELSE 0 END
      + COALESCE(s.anteil * h.summe_hilfskosten, 0)                         AS umlage,
    p.primaerkosten
      + CASE WHEN ks.ist_hilfskostenstelle = 1 THEN -p.primaerkosten ELSE 0 END
      + COALESCE(s.anteil * h.summe_hilfskosten, 0)                         AS endkosten,
    s.anteil                                                                AS schluessel_anteil
FROM primaer p
JOIN dim_datum d ON d.datum = p.datum
JOIN dim_kostenstelle ks ON ks.kostenstelle_id = p.kostenstelle_id
JOIN hilfskosten h ON h.datum = p.datum AND h.szenario = p.szenario
LEFT JOIN schluessel s ON s.datum = p.datum AND s.szenario = p.szenario
                      AND s.kostenstelle_id = p.kostenstelle_id;
