#!/usr/bin/env python3
"""Baut den Live-Foliensatz material/LE08/Bias_Live.pptx (Ergaenzung zu LE 8).

Drei Folien enthalten benannte Formen fuer die VBA-Makros aus
material/LE08/BiasLive.bas:

  1. Schachteln: Bias und Noise (Strichliste und Schaetzungen aus dem Hoersaal)
  2. Bias-Rechner (Beispiel Mitbewohnerin, alle Werte per Klick aenderbar)
  3. Ein Befund und seine Replikationen (Bayes-Faktoren als Kette)

Die Folien sind editierbar, ohne Bilder und Links, damit
tools/pptx_live_einfuegen.py sie in die volle Vorlesungs-PPTX kopieren kann.
Sprechernotizen erklaeren jede Folie. Aufbau und Farben wie
tools/le06_live_folien.py.

    <venv>/bin/python tools/le08_live_folien.py

Benoetigt python-pptx.
"""
import os

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu

HIER = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ZIEL = os.path.join(HIER, "material", "LE08", "Bias_Live.pptx")

VIOLETT = RGBColor(0x66, 0x38, 0xB6)
VIOLETT_HELL = RGBColor(0xC9, 0xB8, 0xE8)
VIOLETT_BLASS = RGBColor(0xF1, 0xEC, 0xFA)
CYAN = RGBColor(0x00, 0x7F, 0x9A)
CYAN_BLASS = RGBColor(0xE3, 0xF5, 0xFE)
BERNSTEIN = RGBColor(0xB4, 0x53, 0x09)
GRAU = RGBColor(0x73, 0x73, 0x73)
GRAU_HELL = RGBColor(0xD9, 0xD9, 0xD9)
GRAU_MITTEL = RGBColor(0xA6, 0xA6, 0xA6)
TINTE = RGBColor(0x22, 0x22, 0x22)
WEISS = RGBColor(0xFF, 0xFF, 0xFF)
SCHRIFT = "Calibri"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
LEER = prs.slide_layouts[6]
SW, SH = prs.slide_width, prs.slide_height
FUSS = "LE 8 Kognitive Verzerrungen · Live-Folien"
nummer = [0]


# ---------------------------------------------------------------------------
# Bausteine (wie in le06_live_folien.py)
# ---------------------------------------------------------------------------

def textfeld(folie, x, y, w, h, absaetze, groesse=20, farbe=TINTE, fett=False, ausrichtung=PP_ALIGN.LEFT,
             anker=MSO_ANCHOR.TOP, name=None):
    """absaetze: Liste aus str oder (str, dict) mit Optionen groesse/farbe/fett/kursiv/punkt/abstand."""
    tb = folie.shapes.add_textbox(x, y, w, h)
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anker
    tf.margin_left = tf.margin_right = Inches(0.05)
    for i, a in enumerate(absaetze):
        text, opt = (a, {}) if isinstance(a, str) else a
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = opt.get("ausrichtung", ausrichtung)
        p.space_after = Pt(opt.get("abstand", 6))
        if opt.get("punkt"):
            text = "•  " + text
        r = p.add_run()
        r.text = text
        f = r.font
        f.name = SCHRIFT
        f.size = Pt(opt.get("groesse", groesse))
        f.bold = opt.get("fett", fett)
        f.italic = opt.get("kursiv", False)
        f.color.rgb = opt.get("farbe", farbe)
    return tb


def kasten(folie, x, y, w, h, absaetze, fuellung=VIOLETT_BLASS, rand=VIOLETT, groesse=18, name=None,
           ausrichtung=PP_ALIGN.LEFT, anker=MSO_ANCHOR.MIDDLE, form=MSO_SHAPE.ROUNDED_RECTANGLE, farbe=TINTE):
    s = folie.shapes.add_shape(form, x, y, w, h)
    if name:
        s.name = name
    if form == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = 0.08
    s.fill.solid()
    s.fill.fore_color.rgb = fuellung
    if rand is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = rand
        s.line.width = Pt(1.25)
    s.shadow.inherit = False
    tf = s.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anker
    tf.margin_left = tf.margin_right = Inches(0.1)
    tf.margin_top = tf.margin_bottom = Inches(0.05)
    for i, a in enumerate(absaetze):
        text, opt = (a, {}) if isinstance(a, str) else a
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = opt.get("ausrichtung", ausrichtung)
        p.space_after = Pt(opt.get("abstand", 4))
        r = p.add_run()
        r.text = text
        r.font.name = SCHRIFT
        r.font.size = Pt(opt.get("groesse", groesse))
        r.font.bold = opt.get("fett", False)
        r.font.italic = opt.get("kursiv", False)
        r.font.color.rgb = opt.get("farbe", farbe)
    return s


def knopf(folie, x, y, w, h, text, name, fuellung=VIOLETT, groesse=14):
    s = kasten(folie, x, y, w, h, [(text, {"fett": True, "farbe": WEISS, "groesse": groesse})], fuellung=fuellung,
               rand=None, name=name, ausrichtung=PP_ALIGN.CENTER)
    s.adjustments[0] = 0.25
    return s


def rechteck(folie, x, y, w, h, farbe, name=None, rand=None, verborgen=False):
    s = folie.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    if name:
        s.name = name
    s.fill.solid()
    s.fill.fore_color.rgb = farbe
    if rand is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = rand
        s.line.width = Pt(0.75)
    s.shadow.inherit = False
    if verborgen:
        verberge(s)
    return s


def verberge(sh):
    sh._element.nvSpPr.cNvPr.set("hidden", "1")


def notizen(folie, text):
    folie.notes_slide.notes_text_frame.text = text.strip()


def neue_folie(titel, untertitel=None, teil=None):
    nummer[0] += 1
    f = prs.slides.add_slide(LEER)
    leiste = f.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.18), SH)
    leiste.fill.solid()
    leiste.fill.fore_color.rgb = VIOLETT
    leiste.line.fill.background()
    if teil:
        textfeld(f, Inches(0.55), Inches(0.22), Inches(8), Inches(0.35), [teil], groesse=13, farbe=CYAN, fett=True)
    textfeld(f, Inches(0.55), Inches(0.48), Inches(12.3), Inches(0.8), [titel], groesse=30, farbe=VIOLETT,
             fett=True)
    if untertitel:
        textfeld(f, Inches(0.55), Inches(1.12), Inches(12.3), Inches(0.5), [untertitel], groesse=16, farbe=GRAU)
    linie = f.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0.55), Inches(7.05), Inches(12.8), Inches(7.05))
    linie.line.color.rgb = GRAU_HELL
    textfeld(f, Inches(0.55), Inches(7.07), Inches(9), Inches(0.35), [FUSS], groesse=11, farbe=GRAU)
    textfeld(f, Inches(11.8), Inches(7.07), Inches(1), Inches(0.35), [str(nummer[0])], groesse=11, farbe=GRAU,
             ausrichtung=PP_ALIGN.RIGHT)
    return f


def punkte(folie, x, y, w, h, zeilen, groesse=20):
    return textfeld(folie, x, y, w, h, [(z, {"punkt": True, "abstand": 10}) for z in zeilen], groesse=groesse)


LINKS = Inches(0.55)
BREIT = Inches(12.25)

# ---------------------------------------------------------------------------
# Titel
# ---------------------------------------------------------------------------
nummer[0] += 1
f = prs.slides.add_slide(LEER)
hg = rechteck(f, 0, 0, SW, SH, VIOLETT)
textfeld(f, Inches(1), Inches(1.9), Inches(11.3), Inches(1.0), ["Kognitive Verzerrungen"], groesse=24,
         farbe=VIOLETT_HELL, fett=True)
textfeld(f, Inches(1), Inches(2.5), Inches(11.3), Inches(2.0), ["Live-Folien: Bias messen –", "und mit Bayes lindern"],
         groesse=46, farbe=WEISS, fett=True)
textfeld(f, Inches(1), Inches(4.4), Inches(11.3), Inches(1.2),
         ["Schachteln: Bias und Noise · Bias-Rechner · Ein Befund und seine Replikationen"], groesse=22, farbe=WEISS)
textfeld(f, Inches(1), Inches(6.2), Inches(11.3), Inches(0.5), ["Prof. Dr. Markus Pfeil"], groesse=18,
         farbe=VIOLETT_HELL)
notizen(f, """
Drei interaktive Folien zu LE 8. Sie brauchen das Makro-Modul BiasLive.bas (Einbau: material/LE08/ANLEITUNG.md).
Dieselben Folien stecken in der vollen Vorlesungs-PPTX hinter den passenden Folien:
„Was ist passiert?“ (Schachteln), „Beispiel 1: Woher kommen die 80 %?“ (Bias-Rechner) und
„Auflösung: Was danach geschah“ (Befund und Replikationen).
Ohne Makros: der Bias-Rechner im Browser (material/LE08/bias_rechner.html, auch als Webseite).
""")

# ---------------------------------------------------------------------------
# Live 1: Schachteln - Bias und Noise
# ---------------------------------------------------------------------------
f = neue_folie("Live: Drei Schachteln – Bias und Noise",
               "Strichliste und Schätzungen aus dem Hörsaal eintragen (Vortragsmodus, Knöpfe rechts).",
               "Staunmoment")
FX, FY, FW, FH = Inches(0.75), Inches(1.75), Inches(8.4), Inches(3.55)
BMAX = 150.0  # Achse 0 bis 150 g
feld = rechteck(f, FX, FY, FW, FH, RGBColor(0xFA, 0xFA, 0xFA), name="boxFeld", rand=GRAU_HELL)
# Streuband (Mittelwert +- SD), Mittelwertlinie, Punkte: anfangs verborgen
rechteck(f, FX, FY, Inches(0.5), FH, VIOLETT_BLASS, name="boxBand", verborgen=True)
for i in range(80):
    d = f.shapes.add_shape(MSO_SHAPE.OVAL, FX, FY + FH - Inches(0.16), Inches(0.15), Inches(0.15))
    d.name = f"boxDot{i + 1:02d}"
    d.fill.solid()
    d.fill.fore_color.rgb = VIOLETT
    d.line.color.rgb = WEISS
    d.line.width = Pt(0.5)
    d.shadow.inherit = False
    verberge(d)
rechteck(f, FX, FY, Pt(2.5), FH, VIOLETT, name="boxMittel", verborgen=True)
textfeld(f, FX, FY + Inches(0.05), Inches(1.6), Inches(0.35), ["Mittelwert"], groesse=13, farbe=VIOLETT, fett=True,
         name="boxMittelLab")
verberge(f.shapes[-1])
# Waage: 56 g (fest)
xw = FX + int(FW * 56 / BMAX)
rechteck(f, xw - Pt(1.25), FY, Pt(2.5), FH, CYAN, name="boxWahr")
textfeld(f, xw + Inches(0.05), FY + Inches(0.05), Inches(1.6), Inches(0.35), ["Waage: 56 g"], groesse=13,
         farbe=CYAN, fett=True)
for g in range(0, 151, 25):
    x = FX + int(FW * g / BMAX)
    textfeld(f, x - Inches(0.35), FY + FH + Inches(0.02), Inches(0.7), Inches(0.3), [f"{g}"], groesse=13,
             farbe=GRAU, ausrichtung=PP_ALIGN.CENTER)
textfeld(f, FX, FY + FH + Inches(0.3), FW, Inches(0.3), ["geschätztes Gewicht des Stapels in g"], groesse=13,
         farbe=GRAU, ausrichtung=PP_ALIGN.CENTER)
kasten(f, FX, Inches(5.95), FW, Inches(0.95), [
    ("Bias: Fast alle weichen in dieselbe Richtung ab – die einzelne Schachtel fühlt sich schwerer an (Strichliste).",
     {"groesse": 15}),
    ("Noise: Die Schätzungen derselben Sache streuen – Standardabweichung der Punkte (violettes Band).",
     {"groesse": 15}),
], anker=MSO_ANCHOR.MIDDLE)
RX, RW = Inches(9.45), Inches(3.35)
textfeld(f, RX, Inches(1.7), RW, Inches(0.6), ["Die einzelne Schachtel fühlte sich schwerer an als der Stapel:"],
         groesse=13, farbe=GRAU)
knopf(f, RX, Inches(2.3), Inches(1.6), Inches(0.5), "ja  +1", "btnBoxJa")
knopf(f, RX + Inches(1.75), Inches(2.3), Inches(1.6), Inches(0.5), "nein  +1", "btnBoxNein", GRAU)
textfeld(f, RX, Inches(2.85), RW, Inches(0.4), ["ja: 0   ·   nein: 0"], groesse=16, fett=True, farbe=VIOLETT,
         name="boxStrich", ausrichtung=PP_ALIGN.CENTER)
knopf(f, RX, Inches(3.35), RW, Inches(0.5), "Schätzungen eingeben …", "btnBoxEingabe", CYAN)
knopf(f, RX, Inches(3.95), Inches(1.6), Inches(0.45), "Zufallsdaten", "btnBoxBeispiel", CYAN, groesse=12)
knopf(f, RX + Inches(1.75), Inches(3.95), Inches(1.6), Inches(0.45), "Zurücksetzen", "btnBoxReset", GRAU,
      groesse=12)
kasten(f, RX, Inches(4.55), RW, Inches(2.35),
       [("Noch keine Daten.", {"groesse": 15, "fett": True, "farbe": VIOLETT}),
        ("Vortragsmodus starten, Hände zählen und Schätzungen eintippen.", {"groesse": 13})],
       name="boxInfo", anker=MSO_ANCHOR.TOP)
notizen(f, """
VBA-Folie (Makros aus material/LE08/BiasLive.bas, Anleitung in material/LE08/ANLEITUNG.md).
Ablauf direkt nach dem Heben:
1. Strichliste per Handzeichen: „Bei wem fühlte sich die einzelne Schachtel schwerer an?“ – Zahl der Hände mit „ja +1“
   bzw. „nein +1“ eintragen (mehrfach klicken).
2. „Schätzungen eingeben …“: Zettel einsammeln oder vorlesen lassen, Zahlen durch Leerzeichen getrennt eintippen
   (z. B. 80 120 65 90). Mehrfach möglich, bis zu 80 Werte.
3. Die cyanfarbene Linie ist die Waage (56 g). Violett: Mittelwert der Schätzungen und das Band ± eine Standardabweichung.
Deutung: Die Strichliste zeigt Bias (fast alle in dieselbe Richtung). Die Breite des Bandes zeigt Noise
(dieselbe Sache, sehr verschiedene Urteile). Der Abstand des Mittelwerts von 56 g ist ein zweiter, möglicher Bias.
„Zufallsdaten“ erzeugt 20 erfundene Schätzungen zum Ausprobieren vor der Stunde – keine echten Daten.
""")

# ---------------------------------------------------------------------------
# Live 2: Bias-Rechner
# ---------------------------------------------------------------------------
f = neue_folie("Live: Der Bias-Rechner",
               "Jede Zahl und jeder Beleg ist anklickbar (Vortragsmodus). Voreingestellt: Beispiel Mitbewohnerin.",
               "Bayes gegen Bias")
# Kopfzeile: Basisrate und Bauchgefuehl
textfeld(f, LINKS, Inches(1.65), Inches(1.6), Inches(0.4), ["Basisrate:"], groesse=15, fett=True)
knopf(f, Inches(2.1), Inches(1.62), Inches(3.9), Inches(0.42), "a = 10 von 100  →  Chance 1 : 9", "btnBrA", CYAN,
      groesse=14)
textfeld(f, Inches(6.3), Inches(1.65), Inches(1.7), Inches(0.4), ["Bauchgefühl:"], groesse=15, fett=True)
knopf(f, Inches(7.95), Inches(1.62), Inches(1.3), Inches(0.42), "80 %", "btnBrGut", BERNSTEIN, groesse=14)
knopf(f, Inches(9.55), Inches(1.62), Inches(1.55), Inches(0.42), "Beispiel", "btnBrReset", GRAU, groesse=12)
knopf(f, Inches(11.25), Inches(1.62), Inches(1.55), Inches(0.42), "Leeren", "btnBrLeer", GRAU, groesse=12)
# Tabelle der Belege
SP = [  # (x, Breite, Kopf)
    (Inches(0.55), Inches(5.0), "Beleg (anklicken zum Ändern)"),
    (Inches(5.65), Inches(0.8), "x von 10"),
    (Inches(6.55), Inches(0.8), "y von 10"),
    (Inches(7.45), Inches(0.95), "F = x / y"),
    (Inches(8.5), Inches(1.0), "zählt?"),
    (Inches(9.6), Inches(1.6), "Chance danach"),
]
TY = Inches(2.25)
for x, w, kopf in SP:
    textfeld(f, x, TY, w, Inches(0.32), [kopf], groesse=12, farbe=GRAU, fett=True,
             ausrichtung=PP_ALIGN.LEFT if kopf.startswith("Beleg") else PP_ALIGN.CENTER)
BELEGE = [
    ("antwortet auf meine Nachricht nur mit „ok“", 6, 3, True),
    ("hat ihre Zimmertür zugemacht (macht sie fast immer)", 9, 9, True),
    ("sagt beim Frühstück wenig", 6, 4, True),
    ("bringt mir ungefragt einen Kaffee mit", 1, 4, True),
    ("Antwort auf die direkte Frage: „Nein, alles gut“", 3, 9, False),
]
ZH = Inches(0.47)
for i, (text, x, y, an) in enumerate(BELEGE, start=1):
    zy = TY + Inches(0.36) + (i - 1) * ZH
    kasten(f, SP[0][0], zy, SP[0][1], ZH - Inches(0.06), [(text, {"groesse": 14})], fuellung=WEISS, rand=GRAU_HELL,
           name=f"btnBrT{i}", anker=MSO_ANCHOR.MIDDLE)
    kasten(f, SP[1][0], zy, SP[1][1], ZH - Inches(0.06), [(str(x), {"groesse": 15, "fett": True})],
           fuellung=CYAN_BLASS, rand=CYAN, name=f"btnBrX{i}", ausrichtung=PP_ALIGN.CENTER)
    kasten(f, SP[2][0], zy, SP[2][1], ZH - Inches(0.06), [(str(y), {"groesse": 15, "fett": True})],
           fuellung=CYAN_BLASS, rand=CYAN, name=f"btnBrY{i}", ausrichtung=PP_ALIGN.CENTER)
    textfeld(f, SP[3][0], zy, SP[3][1], ZH - Inches(0.06), [f"×{x / y:.2f}".replace(".", ",")], groesse=15,
             fett=True, farbe=VIOLETT, name=f"brF{i}", ausrichtung=PP_ALIGN.CENTER, anker=MSO_ANCHOR.MIDDLE)
    knopf(f, SP[4][0], zy + Inches(0.03), SP[4][1], ZH - Inches(0.12), "zählt" if an else "aus", f"btnBrAn{i}",
          VIOLETT if an else GRAU_MITTEL, groesse=12)
    textfeld(f, SP[5][0], zy, SP[5][1], ZH - Inches(0.06), ["–"], groesse=15, name=f"brCh{i}",
             ausrichtung=PP_ALIGN.CENTER, anker=MSO_ANCHOR.MIDDLE)
# Balken: Bauchgefuehl, Bauchrechnung, Rechnung (0..100 %)
BX, BW = Inches(2.35), Inches(7.0)
BY0 = Inches(5.2)
BH, BAB = Inches(0.32), Inches(0.45)
rechteck(f, BX, BY0 - Inches(0.08), BW, BAB * 3 + Inches(0.05), RGBColor(0xFA, 0xFA, 0xFA), name="brFeld",
         rand=GRAU_HELL)
rechteck(f, BX, BY0 + 2 * BAB - Inches(0.04), Inches(0.5), BH + Inches(0.08), CYAN_BLASS, name="brBand")
for j, (lab, farbe, nm) in enumerate([("Bauchgefühl", BERNSTEIN, "Gut"), ("Bauchrechnung", GRAU_MITTEL, "Bauch"),
                                      ("Rechnung", VIOLETT, "Rech")]):
    yy = BY0 + j * BAB
    textfeld(f, LINKS, yy - Inches(0.02), Inches(1.75), BH, [lab], groesse=14, fett=True, farbe=farbe,
             ausrichtung=PP_ALIGN.RIGHT, anker=MSO_ANCHOR.MIDDLE)
    rechteck(f, BX, yy, Inches(1), BH, farbe, name=f"brBar{nm}")
    textfeld(f, BX + Inches(1.05), yy - Inches(0.02), Inches(0.9), BH, ["–"], groesse=14, fett=True, farbe=farbe,
             name=f"brVal{nm}", anker=MSO_ANCHOR.MIDDLE)
for p in (0, 25, 50, 75, 100):
    x = BX + int(BW * p / 100)
    textfeld(f, x - Inches(0.35), BY0 + 3 * BAB - Inches(0.02), Inches(0.7), Inches(0.28), [f"{p} %"], groesse=11,
             farbe=GRAU, ausrichtung=PP_ALIGN.CENTER)
kasten(f, Inches(9.6), Inches(5.1), Inches(3.2), Inches(1.88),
       [("Rechnung", {"groesse": 15, "fett": True, "farbe": VIOLETT}),
        ("Vortragsmodus starten und einen Knopf klicken.", {"groesse": 13})],
       name="brInfo", anker=MSO_ANCHOR.TOP)
notizen(f, """
VBA-Folie (BiasLive.bas). Voreingestellt ist das Beispiel aus Folien und Übungsblatt C (Mitbewohnerin).
Ablauf:
1. Bauchgefühl erfragen (Handzeichen oder eine Person) und auf den Bernstein-Knopf klicken, Zahl eintragen.
2. Zeilen nacheinander besprechen: x = „An 10 Tagen, an denen sie sauer ist, sähe ich das an x“, y = dasselbe für
   normale Tage. F = x / y. Die Spalte „Chance danach“ multipliziert nur den linken Teil der Chance.
3. Den grauen Balken zeigen: Bauchrechnung = Chance 1 : 1 und nur Belege mit F > 1 (wie das Gefühl rechnet).
   Er liegt fast beim Bauchgefühl. Der violette Balken ist die Rechnung, das hellblaue Band die Gegenprobe
   (halbe bis doppelte Basisrate).
4. Kaffee auf „aus“ schalten: So rechnet, wer den Gegenbeleg übersieht. Basisrate auf 50 setzen: So rechnet, wer sie
   übergeht.
5. Zeile 5 „zählt“: die Antwort auf die direkte Frage – das Verfahren, das die Frage klärt (Faktor bis 50 % im Infokasten).
Eigenes Beispiel aus dem Hörsaal: „Leeren“, dann Basisrate, Bauchgefühl und Belege anklicken.
""")

# ---------------------------------------------------------------------------
# Live 3: Ein Befund und seine Replikationen
# ---------------------------------------------------------------------------
f = neue_folie("Live: Ein Befund und seine Replikationen",
               "Basisrate wählen, dann Belege der Reihe nach anklicken. Jeder Balken: P(Effekt ist echt) nach diesem Schritt.",
               "Bayes gegen Bias")
GX, GY, GW, GH = Inches(0.75), Inches(1.8), Inches(8.3), Inches(3.6)
rechteck(f, GX, GY, GW, GH, RGBColor(0xFA, 0xFA, 0xFA), name="repFeld", rand=GRAU_HELL)
y50 = GY + int(GH * 0.15) + int(GH * 0.85 * 0.5)
l50 = f.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, GX, y50, GX + GW, y50)
l50.line.color.rgb = GRAU_MITTEL
l50.line.dash_style = MSO_LINE_DASH_STYLE.DASH
textfeld(f, GX + GW - Inches(0.7), y50 - Inches(0.3), Inches(0.7), Inches(0.28), ["50 %"], groesse=11, farbe=GRAU,
         ausrichtung=PP_ALIGN.RIGHT)
NBAR = 8
spalte = GW / NBAR
for i in range(NBAR):
    x = int(GX + i * spalte + spalte * 0.18)
    w = int(spalte * 0.64)
    rechteck(f, x, GY + GH - Emu(1), w, Emu(1), VIOLETT, name=f"repBar{i + 1}")
    textfeld(f, int(GX + i * spalte), GY + GH - Inches(0.4), int(spalte), Inches(0.32), [""], groesse=14, fett=True,
             farbe=VIOLETT, name=f"repPct{i + 1}", ausrichtung=PP_ALIGN.CENTER)
    textfeld(f, int(GX + i * spalte), GY + GH + Inches(0.03), int(spalte), Inches(0.55), [""], groesse=11,
             farbe=GRAU, name=f"repLab{i + 1}", ausrichtung=PP_ALIGN.CENTER)
RX, RW = Inches(9.35), Inches(3.45)
textfeld(f, RX, Inches(1.75), RW, Inches(0.3), ["Basisrate: echt sind a von 100 Effekten"], groesse=12,
         farbe=GRAU)
knopf(f, RX, Inches(2.05), Inches(1.05), Inches(0.42), "1", "btnRepB1", CYAN)
knopf(f, RX + Inches(1.2), Inches(2.05), Inches(1.05), Inches(0.42), "10", "btnRepB10", VIOLETT)
knopf(f, RX + Inches(2.4), Inches(2.05), Inches(1.05), Inches(0.42), "50", "btnRepB50", CYAN)
textfeld(f, RX, Inches(2.55), RW, Inches(0.3), ["Beleg hinzufügen"], groesse=12, farbe=GRAU)
for k, (text, nm) in enumerate([
    ("signifikant, 1 Maß vorab festgelegt  ×7", "btnRepVorab"),
    ("signifikant, 1 von 12 Maßen  ×1,74", "btnRep12"),
    ("Zeitung berichtet darüber  ×1", "btnRepZeitung"),
    ("Replikation signifikant  ×16", "btnRepJa"),
    ("Replikation nicht signifikant  ×0,21", "btnRepNein"),
]):
    knopf(f, RX, Inches(2.85) + k * Inches(0.5), RW, Inches(0.42), text, nm, VIOLETT, groesse=12)
knopf(f, RX, Inches(5.4), Inches(1.65), Inches(0.42), "Schritt zurück", "btnRepZurueck", GRAU, groesse=12)
knopf(f, RX + Inches(1.8), Inches(5.4), Inches(1.65), Inches(0.42), "Zurücksetzen", "btnRepReset", GRAU, groesse=12)
kasten(f, GX, Inches(6.0), Inches(12.05), Inches(0.92),
       [("Chance vorher 1 : 9", {"groesse": 15, "fett": True, "farbe": VIOLETT}),
        ("Vortragsmodus starten und Belege anklicken.", {"groesse": 13})],
       name="repInfo", anker=MSO_ANCHOR.TOP)
notizen(f, """
VBA-Folie (BiasLive.bas). Die Faktoren sind die aus Folien und Übungsblatt C:
signifikant mit einem vorab festgelegten Maß: Power 0,35 / α 0,05 = 7;
signifikant in einem von zwölf Maßen: 0,80 / 0,46 = 1,74 (1 − 0,95^12 = 0,46);
Zeitungsbericht: Faktor 1 (er hätte über jeden signifikanten Befund berichtet);
präregistrierte Replikation, Power 0,80: signifikant 0,80 / 0,05 = 16, nicht signifikant 0,20 / 0,95 = 0,21.
Vorschläge:
1. Barockmusik: Basisrate 10, „1 von 12 Maßen“: 16 %. Zurücksetzen, „1 Maß vorab“: 44 %. Präregistrierung hält den Faktor groß.
2. Smartphone (Bias-Jagd): Basisrate 10, „1 Maß vorab“ (44 %), „Zeitung“ (bleibt 44 %), „Replikation nicht signifikant“
   (rund 14 %) – Hartmann et al. 2020 und Ruiz Pardo & Minda 2022 fanden keinen Effekt; zweimal klicken: rund 3 %.
3. Basisrate 1 (sehr überraschende Behauptung, etwa Hellsehen): „1 Maß vorab“ bringt nur auf 7 %, eine signifikante
   Replikation auf rund 53 %. Außergewöhnliche Behauptungen brauchen mehr als einen Befund.
Die Zahlen sind Größenordnungen; sie zeigen die Richtung, nicht exakte Werte.
""")

# ---------------------------------------------------------------------------
# Material
# ---------------------------------------------------------------------------
f = neue_folie("Material zum Weiterarbeiten")
punkte(f, LINKS, Inches(1.5), BREIT, Inches(5.4), [
    "BiasLive.bas – Makros für die drei Live-Folien; Einbau in ANLEITUNG.md",
    "bias_rechner.html – derselbe Bias-Rechner im Browser (offline, deutsch/englisch), auch als Webseite",
    "Übungsblatt LE 8, Teil C – Rechenanweisung, zwei vorgerechnete Beispiele, Lückentext für einen eigenen Bias",
    "Übungsblatt LE 8, Teil A, Aufgabe 2 – Bias-Jagd im Zeitungsartikel zur Smartphone-Studie",
    "tools/le08_live_folien.py – erzeugt diesen Foliensatz neu",
], groesse=19)
notizen(f, "Dateien liegen im Ordner material/LE08 neben dieser Präsentation.")

prs.save(ZIEL)
print(f"{ZIEL}: {len(prs.slides)} Folien")
