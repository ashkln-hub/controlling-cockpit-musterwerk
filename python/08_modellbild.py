"""
Zeichnet das Sternschema als Bild powerbi/modell.png (nur reportlab).

reportlab braucht für PNG ein Zusatzmodul (rlPyCairo). Fehlt es, schreibt das Skript
eine PDF-Datei in einen temporären Ordner und wandelt sie mit pdftoppm (Poppler) in PNG um.
"""

import shutil
import subprocess
import tempfile
from pathlib import Path

from reportlab.graphics import renderPDF, renderPM
from reportlab.graphics.shapes import Drawing, Line, Rect, String
from reportlab.lib import colors

BASIS = Path(__file__).resolve().parent.parent
ZIEL = BASIS / "powerbi" / "modell.png"

BREITE, HOEHE = 1200, 760
d = Drawing(BREITE, HOEHE)
d.add(Rect(0, 0, BREITE, HOEHE, fillColor=colors.white, strokeColor=None))

DIM_FARBE = colors.HexColor("#D9E1F2")
FAKT_FARBE = colors.HexColor("#FCE4D6")
RAND = colors.HexColor("#1F3864")


def tabelle(x, y, titel, spalten, farbe, breite=250):
    zeile = 17
    hoehe = 38 + zeile * len(spalten)
    d.add(Rect(x, y - hoehe, breite, hoehe, fillColor=colors.white, strokeColor=RAND, strokeWidth=1.5))
    d.add(Rect(x, y - 28, breite, 28, fillColor=farbe, strokeColor=RAND, strokeWidth=1.5))
    d.add(String(x + 10, y - 19, titel, fontName="Helvetica-Bold", fontSize=13, fillColor=RAND))
    for i, s in enumerate(spalten):
        d.add(String(x + 12, y - 45 - i * zeile, s, fontName="Helvetica", fontSize=11))
    return (x, y, breite, hoehe)


def mitte(box, seite):
    x, y, b, h = box
    return {"links": (x, y - h / 2), "rechts": (x + b, y - h / 2),
            "oben": (x + b / 2, y), "unten": (x + b / 2, y - h)}[seite]


def verbinden(a, b, text_a="1", text_b="*"):
    d.add(Line(a[0], a[1], b[0], b[1], strokeColor=colors.HexColor("#7F7F7F"), strokeWidth=1.4))
    d.add(String(a[0] + (b[0] - a[0]) * 0.08, a[1] + (b[1] - a[1]) * 0.08 + 4, text_a,
                 fontName="Helvetica-Bold", fontSize=11))
    d.add(String(a[0] + (b[0] - a[0]) * 0.9, a[1] + (b[1] - a[1]) * 0.9 + 4, text_b,
                 fontName="Helvetica-Bold", fontSize=11))


d.add(String(30, HOEHE - 35, "Sternschema Controlling-Cockpit Musterwerk Leinetal GmbH (fiktiv)",
             fontName="Helvetica-Bold", fontSize=18, fillColor=RAND))
d.add(String(30, HOEHE - 58, "Drei Faktentabellen mit Feld szenario (Ist, Plan, Forecast). In Power BI ersetzt "
             "die Tabelle Kalender die Tabelle dim_datum.", fontName="Helvetica", fontSize=12))

kalender = tabelle(475, 690, "Kalender / dim_datum",
                   ["datum (Schlüssel)", "jahr", "quartal", "monat", "monat_name"], DIM_FARBE)
kunde = tabelle(30, 520, "dim_kunde", ["kunde_id (Schlüssel)", "kunde", "region", "ist_grosskunde"], DIM_FARBE)
produkt = tabelle(30, 330, "dim_produktgruppe", ["produktgruppe_id (Schlüssel)", "produktgruppe"], DIM_FARBE)
umsatz = tabelle(300, 480, "fakt_umsatz", ["datum", "kunde_id", "produktgruppe_id", "szenario",
                                         "menge", "preis", "umsatz"], FAKT_FARBE, 230)
kosten = tabelle(670, 480, "fakt_kosten", ["datum", "kostenstelle_id", "konto_id", "szenario", "betrag"],
                 FAKT_FARBE, 230)
personal = tabelle(485, 250, "fakt_personal", ["datum", "kostenstelle_id", "szenario",
                                             "anzahl_mitarbeitende"], FAKT_FARBE, 230)
konto = tabelle(930, 560, "dim_konto", ["konto_id (Schlüssel)", "konto", "kontogruppe",
                                       "variabel_oder_fix"], DIM_FARBE)
kst = tabelle(930, 340, "dim_kostenstelle", ["kostenstelle_id (Schlüssel)", "kostenstelle", "bereich",
                                            "produktgruppe_id", "ist_hilfskostenstelle"], DIM_FARBE)

verbinden(mitte(kalender, "unten"), mitte(umsatz, "oben"))
verbinden(mitte(kalender, "unten"), mitte(kosten, "oben"))
verbinden(mitte(kalender, "unten"), mitte(personal, "oben"))
verbinden(mitte(kunde, "rechts"), (umsatz[0], umsatz[1] - 60))
verbinden(mitte(produkt, "rechts"), (umsatz[0], umsatz[1] - 120))
verbinden(mitte(konto, "links"), (kosten[0] + kosten[2], kosten[1] - 60))
verbinden(mitte(kst, "links"), (kosten[0] + kosten[2], kosten[1] - 100))
verbinden(mitte(kst, "links"), mitte(personal, "rechts"))

# dim_produktgruppe zu dim_kostenstelle als Linienzug unten um die Faktentabellen herum
p_unten = mitte(produkt, "unten")
k_unten = mitte(kst, "unten")
grau = colors.HexColor("#7F7F7F")
for a, b in [(p_unten, (p_unten[0], 85)), ((p_unten[0], 85), (k_unten[0], 85)), ((k_unten[0], 85), k_unten)]:
    d.add(Line(a[0], a[1], b[0], b[1], strokeColor=grau, strokeWidth=1.4))
d.add(String(p_unten[0] + 6, p_unten[1] - 16, "1", fontName="Helvetica-Bold", fontSize=11))
d.add(String(k_unten[0] + 6, k_unten[1] - 16, "*", fontName="Helvetica-Bold", fontSize=11))
d.add(String(260, 92, "dim_produktgruppe filtert dim_kostenstelle (100, 110, 120). So lassen sich Kosten "
              "einer Produktgruppe zuordnen.", fontName="Helvetica-Oblique", fontSize=11))
d.add(String(30, 30, "Alle Daten sind fiktiv und mit Python erzeugt.", fontName="Helvetica", fontSize=11,
             fillColor=colors.HexColor("#7F7F7F")))

try:
    renderPM.drawToFile(d, str(ZIEL), fmt="PNG", dpi=96)
except Exception:
    if not shutil.which("pdftoppm"):
        raise SystemExit("Weder rlPyCairo noch pdftoppm gefunden. Bitte eins davon installieren.")
    with tempfile.TemporaryDirectory() as ordner:
        pdf = Path(ordner) / "modell.pdf"
        renderPDF.drawToFile(d, str(pdf))
        subprocess.run(["pdftoppm", "-png", "-r", "96", "-singlefile", str(pdf),
                        str(ZIEL.with_suffix(""))], check=True)
print(f"Gespeichert: {ZIEL}")
