# Anleitung: Power-BI-Bericht Controlling-Cockpit bauen

Alle Daten sind fiktiv und mit Python erzeugt. Diese Anleitung führt Schritt für Schritt zur Datei `Controlling_Cockpit_Musterwerk.pbix`. Zeitbedarf: etwa 2 bis 3 Stunden.

Voraussetzung: Power BI Desktop (kostenlos) und die CSV-Dateien aus `daten/roh/`.

## 1. Daten laden

1. Power BI Desktop öffnen. Start, Daten abrufen, Text/CSV.
2. Diese sieben Dateien nacheinander laden: `dim_produktgruppe.csv`, `dim_kunde.csv`, `dim_kostenstelle.csv`, `dim_konto.csv`, `fakt_umsatz.csv`, `fakt_kosten.csv`, `fakt_personal.csv`.
3. Im Vorschaufenster: Dateiursprung 65001 Unicode (UTF-8), Trennzeichen Komma. Dann auf Daten transformieren klicken, nicht direkt auf Laden.
4. Im Power-Query-Editor die Datentypen prüfen:

| Tabelle | Spalte | Datentyp |
|---|---|---|
| alle Faktentabellen | datum | Datum |
| fakt_umsatz | preis | Dezimalzahl, mit Gebietsschema Englisch (USA) |
| fakt_umsatz | menge, umsatz | Ganze Zahl |
| fakt_kosten | betrag | Ganze Zahl |
| fakt_personal | anzahl_mitarbeitende | Ganze Zahl |
| dim_kostenstelle | produktgruppe_id | Ganze Zahl (leere Werte bleiben leer) |

Wichtig bei `preis`: Die CSV nutzt den Dezimalpunkt. Mit deutschem Gebietsschema liest Power BI aus 53.04 sonst 5304. Deshalb Rechtsklick auf die Spalte, Typ ändern, Mit Gebietsschema, Dezimalzahl, Englisch (USA).

Einfacher und sicherer: In `fakt_umsatz` den automatischen Schritt `Geänderter Typ` löschen und im Erweiterten Editor alle Typen in einem Schritt setzen. Das dritte Argument `"en-US"` sorgt dafür, dass der Punkt als Dezimalzeichen gilt.

```
#"Geänderter Typ" = Table.TransformColumnTypes(
    #"Höher gestufte Header",
    {{"datum", type date}, {"kunde_id", type text}, {"produktgruppe_id", Int64.Type},
     {"szenario", type text}, {"menge", Int64.Type}, {"preis", type number}, {"umsatz", Int64.Type}},
    "en-US"
)
```

Prüfen: Der Filter der Spalte `preis` (nach Mehr laden) zeigt 53,04. Steht dort 53 oder 5304, stimmt der Datentyp nicht.

5. Schließen und übernehmen.

### Pfad als Parameter (Datenordner)

Ohne Parameter steht in jeder Abfrage ein fester Pfad wie `C:\controlling\daten\roh\fakt_umsatz.csv`. Wer das Repo in einen anderen Ordner klont, müsste sieben Abfragen einzeln ändern. Mit einem Parameter ist es eine Stelle.

1. Daten transformieren, Start, Parameter verwalten, Neuer Parameter.
2. Name `Datenordner`, Typ Text, Aktueller Wert zum Beispiel `C:\controlling\daten\roh\` (mit Backslash am Ende).
3. In jeder der sieben Abfragen den Schritt `Quelle` im Erweiterten Editor so ändern, hier am Beispiel `fakt_umsatz`:

```
Quelle = Csv.Document(
    File.Contents(Datenordner & "fakt_umsatz.csv"),
    [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]
),
```

4. Schließen und übernehmen.

Danach reicht nach dem Klonen: Start, Daten transformieren, Parameter bearbeiten, `Datenordner` auf den eigenen Pfad zu `daten\roh\` setzen, Übernehmen.

`dim_datum.csv` wird nicht geladen. Power BI braucht für Zeitintelligenz (TOTALYTD, SAMEPERIODLASTYEAR) eine Datumstabelle mit jedem Tag ohne Lücke. `dim_datum` hat nur Monatserste. Dafür gibt es in Schritt 3 die Tabelle Kalender.

## 2. Beziehungen anlegen (Modellansicht)

Power BI erkennt manche Beziehungen selbst. Alle prüfen und fehlende per Ziehen anlegen. Alle sind 1 zu viele mit einfacher Filterrichtung.

| Von (1) | Nach (viele) |
|---|---|
| Kalender[Date] | fakt_umsatz[datum] |
| Kalender[Date] | fakt_kosten[datum] |
| Kalender[Date] | fakt_personal[datum] |
| dim_kunde[kunde_id] | fakt_umsatz[kunde_id] |
| dim_produktgruppe[produktgruppe_id] | fakt_umsatz[produktgruppe_id] |
| dim_produktgruppe[produktgruppe_id] | dim_kostenstelle[produktgruppe_id] |
| dim_kostenstelle[kostenstelle_id] | fakt_kosten[kostenstelle_id] |
| dim_kostenstelle[kostenstelle_id] | fakt_personal[kostenstelle_id] |
| dim_konto[konto_id] | fakt_kosten[konto_id] |

Die Beziehung von `dim_produktgruppe` zu `dim_kostenstelle` sorgt dafür, dass ein Filter auf eine Produktgruppe auch die Kosten ihrer Fertigungskostenstelle filtert (100, 110 oder 120). So entsteht DB I und DB II je Produktgruppe. Das Bild `modell.png` zeigt das fertige Modell.

## 3. Datumstabelle Kalender anlegen und markieren

1. Modellierung, Neue Tabelle. Den Block `Kalender = ...` aus `measures.dax` einfügen.
2. Tabelle Kalender auswählen. Tabellentools, Als Datumstabelle markieren, Spalte `Date`.
3. Spalte `Monatsname` nach `Monat` sortieren (Spaltentools, Nach Spalte sortieren).
4. Danach die drei Beziehungen zu den Faktentabellen aus Schritt 2 anlegen.

Warum markieren: Erst mit markierter Datumstabelle rechnen TOTALYTD und SAMEPERIODLASTYEAR zuverlässig.

## 4. Tabellen Kennzahlen und Wasserfall, dann Measures einfügen

1. Start, Daten eingeben. Leere Tabelle mit dem Namen `Kennzahlen` laden. Sie nimmt alle Measures auf.
2. Start, Daten eingeben. Tabelle `Wasserfall` mit der Spalte `Schritt` und den Zeilen `1 Preis`, `2 Volumen`, `3 Mix` laden. Die Zahlen am Anfang legen die Reihenfolge im Wasserfall fest.
3. TMDL-Ansicht öffnen (Symbol TMDL in der linken Leiste). Den ganzen Inhalt von `measures_tmdl.tmdl` einfügen und auf Übernehmen klicken. Das legt alle 47 Measures mit Zahlenformat in sechs Anzeigeordnern an.
4. Der Editor meldet danach viele Probleme der Art "Cannot find name". Das ist kein Fehler. Der Editor prüft gegen das Modell vor dem Übernehmen, als die Measures noch fehlten. Entscheidend ist die grüne Meldung, dass die Änderungen übernommen wurden.
5. Prüfen: DAX-Abfrageansicht öffnen, den Inhalt von `measures_abfrage.dax` einfügen und Ausführen. Die Werte müssen Abschnitt 7 entsprechen.
6. Die leere Spalte der Tabelle Kennzahlen ausblenden.

Datei, Optionen und Einstellungen, Optionen, Aktuelle Datei, Regionale Einstellungen: Standard-Gebietsschema für Formatzeichenfolgen auf Deutsch (Deutschland) stellen. Mit der Einstellung Auto zeigen die Visuals sonst 45.9 % statt 45,9 %.

## 5. Fünf Berichtsseiten

Jede Seite bekommt oben ein Textfeld mit einem Satz Kernaussage. Filter für alle Seiten: Kalender[Jahr] = 2026. Auf den Seiten Übersicht, Produktgruppen und Kostenstellen gilt zusätzlich der Seitenfilter Kalender[Monat] kleiner oder gleich 10. Ohne diesen Filter enthält der Plan auch November und Dezember, das Ist aber nur zehn Monate.

Bei allen Diagrammen mit Kalender[Monatsname] auf der Achse: Weitere Optionen, Achse sortieren, Monatsname und Aufsteigend. Sonst sortiert Power BI nach dem Wert.

Bei allen Liniendiagrammen und beim Säulen- und Liniendiagramm: Visual formatieren, Linien, Linientyp auf Linear stellen. Das Standarddesign zeichnet geglättete Kurven. Im Controlling sind gerade Linien üblich, weil eine Kurve zwischen zwei Monaten Werte zeigt, die es nicht gibt.

Feldnamen im Visual: Im Bereich Visualisierungen mit der rechten Maustaste auf das Feld klicken und Für dieses Visual umbenennen wählen. So heißen die Felder im Bericht Produktgruppe, Kostenstelle, Kontogruppe, Region und Monat statt produktgruppe, kostenstelle, kontogruppe, region und Monatsname. Im Wasserfall heißt Schritt dann Ursache und Wasserfall Wert heißt Abweichung. Die Spaltennamen im Datenmodell bleiben unverändert.

### Seite 1: Übersicht

Kernaussage: "Der Umsatz liegt bis Oktober knapp unter Plan, das EBIT deutlich darunter."

| Visual | Typ | Felder |
|---|---|---|
| Ist Januar bis Oktober 2026 | Karte | Umsatz Ist, DB-Marge %, EBIT, EBIT-Marge % |
| Plan Januar bis Oktober 2026 | Karte | Umsatz Plan, DB-Marge Plan %, EBIT Plan, EBIT-Marge Plan % |
| Vorjahr Januar bis Oktober 2025 | Karte | Umsatz Vorjahr Ist-Monate, EBIT Vorjahr Ist-Monate |
| Umsatz je Monat | Liniendiagramm | X: Kalender[Monatsname], Y: Umsatz Ist, Umsatz Plan, Umsatz Vorjahr |

Beträge in den Karten: Anzeigeeinheit Millionen mit zwei Nachkommastellen. Auf ganze Millionen gerundet sehen Plan und Ist beim Umsatz gleich aus.

### Seite 2: Soll-Ist

Kernaussage: "Im August fehlt ein verschobener Großauftrag, sonst liegt der Umsatz nahe am Plan."

Kein Monatsfilter auf dieser Seite, damit der Forecast für November und Dezember sichtbar ist.

| Visual | Typ | Felder |
|---|---|---|
| Umsatz je Monat | Gruppiertes Säulen- und Liniendiagramm | X: Kalender[Monatsname], Säulen: Umsatz Ist, Umsatz Forecast, Linie: Umsatz Plan |
| Soll-Ist je Produktgruppe | Matrix | Zeilen: Kalender[Monatsname], Spalten: dim_produktgruppe[produktgruppe], Werte: Umsatz Plan Ist-Monate, Umsatz Ist, Abweichung absolut, Abweichung % |
| Region | Datenschnitt im Stil Dropdown | dim_kunde[region] |

In der Matrix steht bewusst Umsatz Plan Ist-Monate und nicht Umsatz Plan. Sonst vergleicht die Summenzeile den Jahresplan mit zehn Monaten Ist.

Bedingte Formatierung für Abweichung absolut und Abweichung %: Schriftfarbe rot unter 0, grün über 0.

### Seite 3: Abweichungen

Kernaussage: "Höhere Preise bei Ersatzteilen gleichen den Mengenausfall im August nur zum Teil aus."

| Visual | Typ | Felder |
|---|---|---|
| Plan | Karte links vom Wasserfall | Umsatz Plan Ist-Monate |
| Umsatzabweichung nach Ursache | Wasserfalldiagramm | Kategorie: Wasserfall[Schritt], Y-Achse: Wasserfall Wert |
| Ist | Karte rechts vom Wasserfall | Umsatz Ist |
| Kontrolle | Karte unter dem Wasserfall | Kontrolle Abweichung (muss 0 zeigen) |
| Preisabweichung nach Produktgruppe | Balkendiagramm | Y: dim_produktgruppe[produktgruppe], X: Preisabweichung |

Der Wasserfall liest sich von links nach rechts: Plan, dann Preis, Volumen und Mix, dann Ist. Die Gesamtsumme rechts im Wasserfall ist die Umsatzabweichung.

### Seite 4: Produktgruppen

Kernaussage: "Präzisionsteile verlieren seit April Marge, weil Aluminium teurer geworden ist."

| Visual | Typ | Felder |
|---|---|---|
| DB je Produktgruppe | Gruppiertes Balkendiagramm | Y: dim_produktgruppe[produktgruppe], X: DB I, DB I Plan, DB II, DB II Plan |
| DB-Marge je Monat | Liniendiagramm | X: Kalender[Monatsname], Y: DB-Marge %, Legende: dim_produktgruppe[produktgruppe] |
| DB-Rechnung | Matrix | Zeilen: dim_produktgruppe[produktgruppe], Werte: Umsatz Ist, Variable Kosten Ist, DB I, Fixe Kosten Fertigung Ist, Umlage Ist, DB II |

### Seite 5: Kostenstellen

Kernaussage: "Personal liegt seit Mai in allen Kostenstellen über Plan, die Instandhaltung hatte im Juni einen Einmaleffekt."

| Visual | Typ | Felder |
|---|---|---|
| Kostenabweichung je Kostenstelle | Balkendiagramm | Y: dim_kostenstelle[kostenstelle], X: Kostenabweichung, absteigend sortiert |
| Plan und Ist | Matrix | Zeilen: dim_kostenstelle[kostenstelle], darunter dim_konto[kontogruppe], Werte: Kosten Plan Ist-Monate, Kosten Ist, Kostenabweichung |
| Kennzahlen | Karte | Materialquote %, Personalquote %, Umsatz je Kopf p. a. |

Die Kontogruppe steht in den Zeilen und nicht in den Spalten. Fünf Kontogruppen mal drei Werte wären 15 Spalten. Mit dem Plus neben einer Kostenstelle klappt man die Kontogruppen auf.

## 6. Farbregeln

| Element | Farbe |
|---|---|
| Ist | Dunkelblau #1F3864 |
| Plan | Grau #A6A6A6 |
| Forecast | Hellblau #8EA9DB |
| Vorjahr | Hellgrau #D9D9D9 |
| Abweichung negativ | Rot #C00000 |
| Abweichung positiv | Grün #548235 |

Umsetzung: Im Bereich Design unter Datenfarben Farbe 1 bis 4 auf #1F3864, #A6A6A6, #8EA9DB und #D9D9D9 setzen, unter Stimmungsfarben Positiv #548235 und Negativ #C00000. Wo die Reihenfolge der Datenreihen anders ist, die Farbe im Visual je Datenreihe einstellen (zum Beispiel Umsatz Forecast und Umsatz Plan auf der Seite Soll-Ist).

Ruhiger Hintergrund (weiß), keine 3D-Effekte, Schriftart Segoe UI. Bei Kosten ist eine positive Abweichung schlecht. Die Farben in der Kostenmatrix deshalb umgekehrt einstellen (über 0 rot). Jedes Visual mit Abweichungen bekommt einen Untertitel, der das Vorzeichen erklärt, zum Beispiel: Positiv = besser als Plan, oder bei Kosten: Positiv = Mehrkosten (ungünstig).

## 7. Zahlen prüfen

Die Werte im Bericht müssen mit SQL und Excel übereinstimmen. Stichprobe (Jahr 2026):

| Größe | Erwarteter Wert |
|---|---|
| Umsatz Ist Oktober 2026 | 4.002.646 € |
| EBIT Oktober 2026 | 236.074 € |
| EBIT Juni 2026 | minus 145.387 € |
| Umsatz Ist YTD Oktober 2026 | 38.941.749 € |
| Umsatz Plan YTD Oktober 2026 | 39.104.352 € |
| EBIT YTD Oktober 2026 | 1.814.310 € |
| Preisabweichung YTD | 123.303 € |
| Volumenabweichung YTD | minus 154.202 € |
| Mixabweichung YTD | minus 131.704 € |
| Kontrolle Abweichung | 0 |
| Umsatz Vorjahr Ist-Monate 2026 (Januar bis Oktober 2025) | 36.830.350 € |
| EBIT Vorjahr Ist-Monate 2026 (Januar bis Oktober 2025) | 2.559.336 € |
| Umsatz gegen Vorjahr % 2026 | 5,7 % |
| DB I Januar bis Oktober 2026 | 19.969.895 € |
| DB II Januar bis Oktober 2026 | 7.632.375 € |
| Kostenabweichung Januar bis Oktober 2026 | 1.017.782 € |
| Materialquote % / Personalquote % | 45,9 % / 32,8 % |

Weicht ein Wert ab, zuerst die Datentypen (Schritt 1, Spalte preis) und die Beziehungen (Schritt 2) prüfen.

## 8. Screenshots

Für das README drei Screenshots im Format PNG in den Ordner `bilder/` legen:

| Datei | Seite |
|---|---|
| `uebersicht.png` | Übersicht |
| `soll_ist.png` | Soll-Ist |
| `abweichungen.png` | Abweichungen |

Die fertige Datei als `powerbi/Controlling_Cockpit_Musterwerk.pbix` speichern.
