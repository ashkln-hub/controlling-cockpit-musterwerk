-- Musterwerk Leinetal GmbH (fiktiv)
-- View v_deckungsbeitrag: mehrstufige Deckungsbeitragsrechnung je Monat, Szenario und Produktgruppe.
--
-- Jede Produktgruppe hat genau eine Fertigungskostenstelle (Spalte produktgruppe_id in dim_kostenstelle):
--   100 Präzisionsteile, 110 Baugruppen, 120 Ersatzteile.
-- DB I  = Umsatz minus variable Kosten dieser Kostenstelle.
-- DB II = DB I minus fixe Kosten dieser Kostenstelle nach Umlage aus dem BAB (View v_bab).

DROP VIEW IF EXISTS v_deckungsbeitrag;

CREATE VIEW v_deckungsbeitrag AS
WITH umsatz AS (
    SELECT datum, szenario, produktgruppe_id, SUM(menge) AS menge, SUM(umsatz) AS umsatz
    FROM fakt_umsatz
    GROUP BY datum, szenario, produktgruppe_id
),
kosten AS (
    SELECT
        k.datum,
        k.szenario,
        ks.produktgruppe_id,
        ks.kostenstelle_id,
        SUM(CASE WHEN ko.variabel_oder_fix = 'variabel' THEN k.betrag ELSE 0 END) AS variable_kosten,
        SUM(CASE WHEN ko.variabel_oder_fix = 'fix' THEN k.betrag ELSE 0 END)      AS fixe_kosten_direkt
    FROM fakt_kosten k
    JOIN dim_kostenstelle ks ON ks.kostenstelle_id = k.kostenstelle_id
    JOIN dim_konto ko ON ko.konto_id = k.konto_id
    WHERE ks.produktgruppe_id IS NOT NULL
    GROUP BY k.datum, k.szenario, ks.produktgruppe_id, ks.kostenstelle_id
)
SELECT
    u.datum,
    d.jahr,
    d.monat,
    u.szenario,
    u.produktgruppe_id,
    p.produktgruppe,
    k.kostenstelle_id,
    u.menge,
    u.umsatz,
    k.variable_kosten,
    u.umsatz - k.variable_kosten                                    AS db1,
    k.fixe_kosten_direkt,
    b.umlage_empfang                                                AS umlage,
    k.fixe_kosten_direkt + b.umlage_empfang                         AS fixe_kosten,
    u.umsatz - k.variable_kosten - k.fixe_kosten_direkt - b.umlage_empfang AS db2,
    ROUND(100.0 * (u.umsatz - k.variable_kosten) / u.umsatz, 2)     AS db1_marge_prozent,
    ROUND(100.0 * (u.umsatz - k.variable_kosten - k.fixe_kosten_direkt - b.umlage_empfang)
          / u.umsatz, 2)                                            AS db2_marge_prozent
FROM umsatz u
JOIN dim_datum d ON d.datum = u.datum
JOIN dim_produktgruppe p ON p.produktgruppe_id = u.produktgruppe_id
JOIN kosten k ON k.datum = u.datum AND k.szenario = u.szenario
             AND k.produktgruppe_id = u.produktgruppe_id
JOIN v_bab b ON b.datum = u.datum AND b.szenario = u.szenario
            AND b.kostenstelle_id = k.kostenstelle_id;
