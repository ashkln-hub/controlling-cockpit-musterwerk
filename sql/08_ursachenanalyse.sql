-- Musterwerk Leinetal GmbH (fiktiv)
-- Ursachenanalyse ohne Vorwissen: Von der EBIT-Lücke Schritt für Schritt zur Ursache.
-- Jede Abfrage beantwortet eine Frage und führt zur nächsten. Die Ereignisse E1 bis E6
-- werden hier nicht benutzt. Beispiel: Wie findet man den teureren Aluminiumeinkauf,
-- ohne ihn zu kennen?
-- Ausführen: sqlite3 daten/controlling.db ".read sql/08_ursachenanalyse.sql"

.headers on
.mode column

-- Schritt 1: Wo entsteht die EBIT-Lücke? In welchen Monaten?
SELECT i.monat,
       i.ebit - p.ebit                                  AS ebit_abweichung,
       SUM(i.ebit - p.ebit) OVER (ORDER BY i.monat)     AS ebit_abweichung_kumuliert
FROM v_kpi i
JOIN v_kpi p ON p.jahr = i.jahr AND p.monat = i.monat AND p.szenario = 'Plan'
WHERE i.jahr = 2026 AND i.szenario = 'Ist'
ORDER BY i.monat;

-- Schritt 2: Liegt es am Deckungsbeitrag (Umsatz, variable Kosten) oder an den Fixkosten?
SELECT i.monat,
       i.umsatz - p.umsatz                                                   AS umsatz_abweichung,
       i.db1 - p.db1                                                         AS db1_abweichung,
       -((i.gesamtkosten - i.variable_kosten) - (p.gesamtkosten - p.variable_kosten)) AS fixkosten_wirkung
FROM v_kpi i
JOIN v_kpi p ON p.jahr = i.jahr AND p.monat = i.monat AND p.szenario = 'Plan'
WHERE i.jahr = 2026 AND i.szenario = 'Ist'
ORDER BY i.monat;

-- Schritt 3: Welche Kostenstellen und Kostenarten liegen über Plan (Januar bis Oktober)?
SELECT k.kostenstelle_id,
       ko.kontogruppe,
       SUM(CASE WHEN k.szenario = 'Ist' THEN k.betrag ELSE -k.betrag END) AS abweichung_ytd
FROM fakt_kosten k
JOIN dim_konto ko ON ko.konto_id = k.konto_id
JOIN dim_datum d  ON d.datum = k.datum
WHERE d.jahr = 2026 AND d.monat <= 10 AND k.szenario IN ('Ist', 'Plan')
GROUP BY k.kostenstelle_id, ko.kontogruppe
HAVING ABS(abweichung_ytd) > 50000
ORDER BY abweichung_ytd DESC;

-- Schritt 4: Seit wann steigt die Materialquote? Ein Sprung zeigt einen festen Zeitpunkt.
SELECT i.monat,
       i.materialquote_prozent AS ist,
       p.materialquote_prozent AS plan,
       ROUND(i.materialquote_prozent - p.materialquote_prozent, 2) AS abweichung_pp
FROM v_kpi i
JOIN v_kpi p ON p.jahr = i.jahr AND p.monat = i.monat AND p.szenario = 'Plan'
WHERE i.jahr = 2026 AND i.szenario = 'Ist'
ORDER BY i.monat;

-- Schritt 5: Steigen die Materialkosten je Stück? Menge und Mix fallen so heraus.
WITH material AS (
    SELECT k.datum, k.szenario, ks.produktgruppe_id, SUM(k.betrag) AS material
    FROM fakt_kosten k
    JOIN dim_konto ko        ON ko.konto_id = k.konto_id
    JOIN dim_kostenstelle ks ON ks.kostenstelle_id = k.kostenstelle_id
    WHERE ko.kontogruppe = 'Material'
    GROUP BY k.datum, k.szenario, ks.produktgruppe_id
),
menge AS (
    SELECT datum, szenario, produktgruppe_id, SUM(menge) AS menge
    FROM fakt_umsatz
    GROUP BY datum, szenario, produktgruppe_id
)
SELECT d.monat,
       m.produktgruppe_id,
       ROUND(1.0 * m.material / n.menge, 2)                           AS ist_je_stueck,
       ROUND(1.0 * mp.material / np.menge, 2)                         AS plan_je_stueck,
       ROUND(100.0 * (m.material * 1.0 / n.menge) / (mp.material * 1.0 / np.menge) - 100, 1) AS abweichung_prozent
FROM material m
JOIN menge n     ON n.datum = m.datum AND n.szenario = m.szenario AND n.produktgruppe_id = m.produktgruppe_id
JOIN material mp ON mp.datum = m.datum AND mp.szenario = 'Plan' AND mp.produktgruppe_id = m.produktgruppe_id
JOIN menge np    ON np.datum = m.datum AND np.szenario = 'Plan' AND np.produktgruppe_id = m.produktgruppe_id
JOIN dim_datum d ON d.datum = m.datum
WHERE d.jahr = 2026 AND m.szenario = 'Ist'
ORDER BY m.produktgruppe_id, d.monat;

-- Schritt 6: Welches Material? Aufteilung nach Konto, je Stück, vor und nach dem Sprung.
WITH material AS (
    SELECT k.datum, k.szenario, k.konto_id, ks.produktgruppe_id, SUM(k.betrag) AS betrag
    FROM fakt_kosten k
    JOIN dim_kostenstelle ks ON ks.kostenstelle_id = k.kostenstelle_id
    WHERE k.konto_id IN (5000, 5010)
    GROUP BY k.datum, k.szenario, k.konto_id, ks.produktgruppe_id
),
menge AS (
    SELECT datum, szenario, produktgruppe_id, SUM(menge) AS menge
    FROM fakt_umsatz
    GROUP BY datum, szenario, produktgruppe_id
),
je_stueck AS (
    SELECT d.monat, m.konto_id, m.produktgruppe_id,
           (1.0 * m.betrag / n.menge) / (1.0 * mp.betrag / np.menge) AS faktor
    FROM material m
    JOIN menge n     ON n.datum = m.datum AND n.szenario = m.szenario AND n.produktgruppe_id = m.produktgruppe_id
    JOIN material mp ON mp.datum = m.datum AND mp.szenario = 'Plan' AND mp.konto_id = m.konto_id
                    AND mp.produktgruppe_id = m.produktgruppe_id
    JOIN menge np    ON np.datum = m.datum AND np.szenario = 'Plan' AND np.produktgruppe_id = m.produktgruppe_id
    JOIN dim_datum d ON d.datum = m.datum
    WHERE d.jahr = 2026 AND d.monat <= 10 AND m.szenario = 'Ist'
)
SELECT konto_id,
       produktgruppe_id,
       ROUND(100 * AVG(CASE WHEN monat <= 3 THEN faktor END) - 100, 1) AS abweichung_jan_bis_maerz_prozent,
       ROUND(100 * AVG(CASE WHEN monat >= 4 THEN faktor END) - 100, 1) AS abweichung_ab_april_prozent
FROM je_stueck
GROUP BY konto_id, produktgruppe_id
ORDER BY konto_id, produktgruppe_id;

-- Ergebnis: Nur Aluminium (Konto 5000) ist seit April je Stück teurer, in allen drei
-- Produktgruppen um denselben Satz. Das spricht für einen Einkaufspreis, nicht für
-- Verbrauch oder Ausschuss. Nächster Schritt außerhalb der Daten: Einkaufspreise je kg
-- aus der Materialwirtschaft oder einen Aluminium-Börsenindex für April prüfen.
