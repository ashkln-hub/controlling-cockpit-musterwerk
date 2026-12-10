# Controlling-Cockpit Musterwerk Leinetal GmbH

Monatliches Controlling für ein mittelständisches Industrieunternehmen: Plan und Ist vergleichen, Abweichungen erklären, Forecast anpassen und an die Geschäftsführung berichten.

> **Hinweis: Alle Daten sind fiktiv und mit Python erzeugt.** Die Musterwerk Leinetal GmbH gibt es nicht. Ähnlichkeiten mit echten Unternehmen sind nicht beabsichtigt.

## Fragestellung

Wie entwickelt sich das Ergebnis 2026 gegen den Plan, warum weicht es ab, und was ist zu tun?

Das fiktive Unternehmen ist ein Zulieferer für Metall- und Kunststoffkomponenten mit rund 250 Mitarbeitenden, drei Produktgruppen (Präzisionsteile, Baugruppen, Ersatzteile), 20 Kunden und zehn Kostenstellen. Der Plan 2026 sieht rund 46 Mio. € Umsatz und eine EBIT-Marge von 7 % vor. In die Ist-Daten sind sechs Ereignisse eingebaut, damit jede Abweichung eine Ursache hat:

| Nr. | Ereignis | Zeitpunkt | Einordnung |
|---|---|---|---|
| E1 | Aluminium rund 12 % teurer | ab April 2026 | dauerhaft |
| E2 | Tarifabschluss höher als geplant | ab Mai 2026 | dauerhaft |
| E3 | Großkunde verschiebt Baugruppen-Auftrag | August 2026 | einmalig |
| E4 | Preiserhöhung bei Ersatzteilen | ab Juli 2026 | dauerhaft |
| E5 | Energie günstiger | ab März 2026 | dauerhaft |
| E6 | Ungeplante Maschinenreparatur | Juni 2026 | einmalig |

## Vorgehen in fünf Schritten

| Schritt | Inhalt | Werkzeug |
|---|---|---|
| 1. Daten | Plan 2025 und 2026, Ist 2025, Ist Januar bis Oktober 2026, Forecast November und Dezember im Sternschema | Python (pandas, numpy) |
| 2. Datenbank | Tabellen, Views für Soll-Ist, Deckungsbeitrag, Kostenstellen und BAB, Preis-, Volumen- und Mixabweichung, Kennzahlen, Prüfabfragen | SQLite |
| 3. Excel-Modell | Annahmen, Plan 2026 nur mit Formeln, Soll-Ist, DB-Rechnung, BAB, Abweichungen, Forecast mit Szenario-Schalter, Kontrollzellen | Excel |
| 4. Dashboard | Fünf Seiten: Übersicht, Soll-Ist, Abweichungen, Produktgruppen, Kostenstellen | Power BI |
| 5. Bericht | Monatsbericht Oktober 2026 auf einer Seite: Kernaussagen, Kennzahlen, drei ausgewählte Monate, EBIT-Brücke, Szenarien, Maßnahmen. Zahlen direkt aus der Datenbank | Python (reportlab) |

Fachliche Inhalte: Soll-Ist-Vergleich (Monat und YTD), Abweichungsanalyse nach Preis, Volumen und Mix, mehrstufige Deckungsbeitragsrechnung (DB I und DB II), Kostenstellenrechnung mit Betriebsabrechnungsbogen und einer Umlagestufe, Budget, Rolling Forecast mit drei Szenarien, Kennzahlen mit Vorjahresvergleich, EBIT-Brücke Plan zu Ist und ein Management-Kommentar mit Maßnahmen.

## Wichtigste Ergebnisse

1. Umsatz wächst, EBIT sinkt. Bis Oktober steigt der Umsatz gegen Vorjahr um 5,7 % auf 38,9 Mio. €, das EBIT fällt um 29 % auf 1,8 Mio. €. Das Wachstum war weitgehend geplant (Plan plus 6,2 % durch 4 % mehr Menge und 2 % höhere Preise).
2. Gegen Plan fehlen 1,2 Mio. € EBIT, die EBIT-Marge sinkt von geplanten 7,7 % auf 4,7 %. Die EBIT-Brücke ordnet die Lücke den sechs Ereignissen zu und schließt mit einer Zeile Sonstige Effekte (0 T€ nach Rundung, genau minus 672 €) auf das Ist. Personal ist in Tarif (Satz, minus 216 T€) und Köpfe (Menge, minus 47 T€) getrennt.
3. Bereinigt um die Reparatur (einmalig) liegt das EBIT bei 2,2 Mio. € (Marge 5,6 %). Der verschobene Auftrag (139 T€) bleibt als normales Geschäftsrisiko im Ergebnis. Strukturell belasten Aluminium und Tarif mit 0,9 Mio. € brutto, nach Ersatzteilpreis und Energie bleiben netto 0,6 Mio. €.
4. Für 2026 erwartet der Forecast ein EBIT von 1,9 Mio. € statt 3,2 Mio. €, je nach Szenario 1,6 bis 2,1 Mio. €. Die Maßnahmen für November und Dezember bringen je nach Erfolg 0 bis 119 T€, erwartet 53 T€. Die Annahmen stehen im Bericht. Der Dezember wird wie im Plan negativ (80 % Menge bei gleichen Fixkosten).
5. Sechs Maßnahmen mit EBIT-Wirkung, Verantwortung (Rollen) und Termin: drei kurzfristig für November und Dezember (Aluminiumzuschlag auf Neu- und Spotaufträge, Stellen nur nach Freigabe nachbesetzen, Teillieferung an Kunde 01 in den freien Dezember), drei für 2027. Die Preisgleitklausel mit den drei Großkunden deckt nur rund 38 % der Aluminium-Mehrkosten und bringt je nach Weitergabe 0,2 bis 0,5 Mio. € im Jahr.

Den vollständigen Kommentar zeigt der [Monatsbericht Oktober 2026](bericht/Monatsbericht_2026-10.pdf).

## Ursachenanalyse ohne Vorwissen

Die Ereignisse E1 bis E6 sind selbst gebaut. Die Analyse darf sie deshalb nicht voraussetzen. [sql/08_ursachenanalyse.sql](sql/08_ursachenanalyse.sql) zeigt am Beispiel Aluminium, wie die Ursache aus den Daten allein gefunden wird. Jeder Schritt ist eine Abfrage, und jedes Ergebnis führt zur nächsten Frage.

1. **EBIT-Lücke nach Monaten:** Bis März liegt das EBIT leicht über Plan, ab April jeden Monat darunter. Der Juni fällt mit minus 476 T€ zusätzlich heraus.
2. **Deckungsbeitrag oder Fixkosten:** Ab April fehlen jeden Monat 60 bis 100 T€ DB I, obwohl der Umsatz nahe am Plan liegt. Das Problem sitzt in den variablen Kosten. Der Juni ist ein Fixkosten-Thema (minus 395 T€).
3. **Kostenstellen und Kostenarten:** Material in den Fertigungskostenstellen 100 (plus 441 T€) und 110 (plus 55 T€) liegt über Plan. Dazu kommen Sonstiges in der Instandhaltung 220 (plus 353 T€, der Juni) und Personal.
4. **Materialquote je Monat:** Januar bis März 44,2 bis 44,4 % wie geplant, ab April sprunghaft 46,4 bis 46,9 %. Ein Sprung statt eines Trends deutet auf ein Ereignis mit festem Datum.
5. **Materialkosten je Stück:** Die Stückkosten steigen ab April in den Produktgruppen 1 und 2 im Gleichschritt (Präzisionsteile rund plus 8 %, Baugruppen rund plus 4 %). Menge und Mix sind damit als Ursache ausgeschlossen.
6. **Aufteilung nach Konto:** Nur Aluminium (Konto 5000) ist ab April je Stück rund 12 % teurer, in allen drei Produktgruppen gleich. Kunststoff und Zukaufteile bleiben auf Plan. Der gleiche Satz in allen Gruppen spricht für den Einkaufspreis und gegen Verbrauch oder Ausschuss.

Hypothese: Der Aluminiumpreis ist seit April um rund 12 % gestiegen. Prüfung außerhalb der Daten: Einkaufspreise je kg aus der Materialwirtschaft oder ein Aluminium-Börsenindex für das Frühjahr. Der Unterschied zwischen den Produktgruppen in Schritt 5 erklärt sich durch den Aluminiumanteil am Material (70 % bei Präzisionsteilen, 30 % bei Baugruppen).

## Methodik und ihre Grenzen

- **Preis, Volumen und Mix auf Umsatzbasis:** Die Abweichungsanalyse (View `v_abweichungen`) nutzt die Lehrbuchformel über Stückzahlen aller Produktgruppen. Der Mixeffekt gewichtet die Gruppen nach ihrem Preis. Er gewichtet damit den Umsatz, nicht den Deckungsbeitrag. Eine Verschiebung zu Baugruppen sieht deshalb besser aus, als sie für das Ergebnis ist. [sql/09_abweichungen_db.sql](sql/09_abweichungen_db.sql) rechnet dieselbe Zerlegung auf Basis DB I je Stück und trennt dazu die Kostenabweichung ab (Januar bis Oktober 2026):

  | Abweichung | Umsatzbasis | DB-Basis |
  |---|---|---|
  | Preis | plus 123 T€ | plus 123 T€ |
  | Volumen | minus 154 T€ | minus 81 T€ |
  | Mix | minus 132 T€ | minus 66 T€ |
  | Variable Kosten je Stück (E1, E5) | | minus 551 T€ |
  | Summe | minus 163 T€ Umsatz | minus 575 T€ DB I |

  Werte gerundet, Rundungsdifferenz auf die Position mit dem größten Rest verteilt. Die Kennzahlentabelle im Bericht zeigt für den Umsatz minus 162 T€, weil dort gerundetes Ist minus gerundeter Plan steht (38.942 minus 39.104). Genau sind es minus 162.603 €.

  Auf DB-Basis kostet der Mix nur halb so viel wie die Umsatzsicht zeigt, fast alles davon bei den Baugruppen (verschobener Auftrag). Das eigentliche Ergebnisproblem sind die variablen Kosten je Stück, also Aluminium. Die Abfrage ist eine Ergänzung, Excel und Power BI rechnen weiter auf Umsatzbasis.
- **Kostenabweichungen je Stück:** E1 und E5 sind Stückkostenabweichungen: Ist-Kosten minus Ist-Menge mal Plan-Kosten je Stück. Preis- und Verbrauchsabweichung stecken darin zusammen. Sie zu trennen braucht Mengen in kg und Preise je kg, die das Modell nicht hat. Dafür müsste `01_daten_erzeugen.py` eine Spalte Verbrauch je Stück bekommen.
- **EBIT-Brücke:** Weil E1 und E5 je Stück gerechnet sind, fehlen in der Ereignissicht die Mengeneffekte auf die Kosten und zufällige Schwankungen. Die Brücke zeigt sie als eigene Zeile Sonstige Effekte, damit sie genau schließt. E3 ist die entgangene Menge von Kunde 01 mal Plan-DB I je Stück. Die ganze DB-Abweichung der Baugruppen im August würde Aluminium (E1) und Energie (E5) doppelt zählen. Personal ist wie üblich in Satz und Menge getrennt: Mengeneffekt = (Ist-Köpfe minus Plan-Köpfe) mal Plan-Kosten je Kopf, Satzeffekt = Rest. E2 ist nur der Satzeffekt ab Mai. Das Prüfprotokoll prüft für Oktober und YTD, dass die Brücke schließt.
- **Vorzeichen:** Bei Umsatz, DB und EBIT heißt eine positive Abweichung besser als Plan, bei Kosten heißt sie Mehrkosten. Im Dashboard steht das im Untertitel der Visuals mit Abweichungen.
- **Umlageschlüssel Instandhaltung:** Qualitätssicherung (210) und Instandhaltung (220) werden nach Köpfen auf die Fertigung (100, 110, 120) umgelegt, also rund 47, 37 und 17 %. Für die Qualitätssicherung ist das vertretbar, für die Instandhaltung nicht: Sie hängt an den Maschinen, nicht an den Köpfen. Im Juni verteilt der Schlüssel die Reparatur (E6, 349 T€) nach Köpfen, und der DB II der Präzisionsteile fällt auf 1,2 %, egal welche Maschine ausgefallen ist. Besser wären Maschinenstunden als Schlüssel oder die direkte Belastung über Instandhaltungsaufträge. Mindestens gehört eine einmalige Reparatur wie E6 nicht in die Umlage, sondern direkt auf die verursachende Kostenstelle oder als eigene Zeile unter den DB II. Das Modell hat dafür keine Maschinenstunden, deshalb bleibt der Kopfschlüssel und die Grenze steht hier.
- **Umsatz je Kopf:** Basis ist die Zahl der Mitarbeitenden (Köpfe), nicht Vollzeitstellen. Der Wert ist auf zwölf Monate hochgerechnet.

## Grenzen und Ausbau

Diese Kennzahlen gehören in ein Cockpit für einen Zulieferer, brauchen aber Daten, die das Modell noch nicht erzeugt:

| Thema | Kennzahlen | Fehlende Daten |
|---|---|---|
| Vertrieb | Auftragseingang, Auftragsbestand, Book-to-Bill | Aufträge mit Bestell- und Liefertermin |
| Liquidität | Working Capital, Forderungs- und Lagerreichweite, Cashflow | Bilanzpositionen, Zahlungsziele, Lagerbestand |
| Produktion | OEE, Ausschussquote | Maschinenzeiten, Gut- und Schlechtmengen |
| Material | Preis- und Verbrauchsabweichung getrennt | Verbrauch in kg, Einkaufspreis je kg |
| Personal | Umsatz je Vollzeitstelle | Vollzeitäquivalente statt Köpfe |
| Kostenrechnung | Umlage Instandhaltung nach Maschinenstunden | Maschinenstunden je Kostenstelle, Instandhaltungsaufträge |

## Screenshots

Übersicht

![Übersicht](bilder/uebersicht.png)

Soll-Ist-Vergleich

![Soll-Ist](bilder/soll_ist.png)

Abweichungsanalyse

![Abweichungen](bilder/abweichungen.png)

Datenmodell (Sternschema)

![Datenmodell](powerbi/modell.png)

## Ordnerstruktur

```
controlling-cockpit-musterwerk/
  README.md
  requirements.txt
  daten/
    roh/                    CSV-Dateien (Dimensionen, Fakten, Annahmen)
    controlling.db          SQLite-Datenbank mit allen Views
    pruefprotokoll.txt      Ergebnisse aller Prüfungen
  python/
    01_daten_erzeugen.py    Daten erzeugen (Seed 42)
    02_pruefungen.py        Plausibilitätsprüfungen der Daten
    03_bericht.py           Monatsbericht als PDF und Markdown
    05_datenbank_aufbauen.py  Datenbank anlegen, Views und Prüfabfragen ausführen
    06_excel_erstellen.py   Excel-Modell erzeugen
    07_excel_abgleich.py    Stichprobe SQL, Excel und Bericht
    08_modellbild.py        Bild des Sternschemas
    protokoll.py            Hilfsfunktion für das Prüfprotokoll
  sql/
    01_tabellen.sql         Tabellen mit Primär- und Fremdschlüsseln
    02_laden.sql            CSV laden (SQLite, Variante PostgreSQL als Kommentar)
    03_soll_ist.sql         View v_soll_ist
    04_deckungsbeitrag.sql  View v_deckungsbeitrag
    05_kostenstellen.sql    Views v_kostenstellen und v_bab
    06_abweichungen.sql     Views v_abweichungen und v_abweichungen_gruppe
    07_kpi.sql              View v_kpi
    08_ursachenanalyse.sql  Ursachenanalyse in sechs Abfragen ohne Vorwissen
    09_abweichungen_db.sql  Preis, Volumen, Mix auf Basis DB I
    99_pruefungen.sql       Prüfabfragen mit OK oder FEHLER
  excel/
    Controlling_Modell_Musterwerk.xlsx
  powerbi/
    Controlling_Cockpit_Musterwerk.pbix  Power-BI-Bericht mit fünf Seiten
    measures.dax            alle Measures mit Kommentaren
    measures_tmdl.tmdl      alle Measures als Skript für die TMDL-Ansicht
    measures_abfrage.dax    Prüfabfrage mit den Werten der Stichprobe
    anleitung_power_bi.md   Aufbau des Berichts Schritt für Schritt
    modell.png              Sternschema
  bericht/
    Monatsbericht_2026-10.pdf
    Monatsbericht_2026-10.md
  bilder/
    uebersicht.png
    soll_ist.png
    abweichungen.png
```

## Nachbauen

Voraussetzung: Python 3.10 oder neuer.

```
pip install -r requirements.txt
python python/01_daten_erzeugen.py
python python/02_pruefungen.py
python python/05_datenbank_aufbauen.py
python python/06_excel_erstellen.py
python python/03_bericht.py
python python/08_modellbild.py
```

`06_excel_erstellen.py` schreibt die Formeln, aber keine berechneten Werte. Vor dem Abgleich `07_excel_abgleich.py` muss die Datei deshalb einmal berechnet werden: in Excel öffnen und speichern, oder ohne Excel mit LibreOffice:

```
soffice --headless --calc --convert-to xlsx --outdir excel/berechnet excel/Controlling_Modell_Musterwerk.xlsx
python python/07_excel_abgleich.py excel/berechnet/Controlling_Modell_Musterwerk.xlsx
```

Die Datei im Repo ist bereits berechnet. Ohne Neuaufbau reicht `python python/07_excel_abgleich.py`.

Die Skripte werden in dieser Reihenfolge ausgeführt. Jedes Prüfskript schreibt sein Ergebnis in `daten/pruefprotokoll.txt`.

**SQL:** Die Datenbank `daten/controlling.db` liegt fertig im Repo und lässt sich mit jedem SQLite-Werkzeug öffnen (zum Beispiel DB Browser for SQLite). Neu aufbauen mit der SQLite-Kommandozeile aus dem Hauptordner:

```
sqlite3 daten/controlling.db
.read sql/01_tabellen.sql
.read sql/02_laden.sql
.read sql/03_soll_ist.sql
.read sql/04_deckungsbeitrag.sql
.read sql/05_kostenstellen.sql
.read sql/06_abweichungen.sql
.read sql/07_kpi.sql
.read sql/99_pruefungen.sql
.read sql/08_ursachenanalyse.sql
.read sql/09_abweichungen_db.sql
```

**Excel:** `excel/Controlling_Modell_Musterwerk.xlsx` öffnen. Eingaben nur im Blatt Annahmen ändern. Das Deckblatt zeigt, ob alle Kontrollzellen OK sind. Nach dem Speichern prüft `python python/07_excel_abgleich.py` die Stichprobe Januar, Juni und Oktober gegen SQL und Bericht.

**Power BI:** `powerbi/Controlling_Cockpit_Musterwerk.pbix` mit Power BI Desktop öffnen. Die Datei liest die CSV-Dateien über den Power-Query-Parameter `Datenordner`. Nach dem Klonen unter Start, Daten transformieren, Parameter bearbeiten den eigenen Pfad zu `daten\roh\` eintragen und übernehmen. Den Aufbau Schritt für Schritt zeigt [powerbi/anleitung_power_bi.md](powerbi/anleitung_power_bi.md).

## Kontakt

LinkedIn: https://www.linkedin.com/in/ashraf-al-keilani
GitHub: https://github.com/ashkln-hub
