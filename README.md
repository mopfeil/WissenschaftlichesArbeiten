# Wissenschaftliches Arbeiten (WuZ)

Vorlesungsmaterial zum Modul *Wissenschaftliches Arbeiten* in der Fassung
*Wissenschaft und Zauberkunst* (Prof. Dr. Markus Pfeil, RWU). Grundlage ist das
13-Wochen-Curriculum aus Kapitel 15 des Buches *Wissenschaft und Zauberkunst –
Wie wir uns ein besseres Bild von der Welt machen*. Jede Lehreinheit beginnt mit
einem Staunmoment (Zauberkunststück oder Selbstversuch), der das Methodenthema
der Woche vorwegnimmt.

| Ordner / Datei   | Inhalt                                                        |
|------------------|---------------------------------------------------------------|
| `pdf/`           | Skript, Folien und Handouts, fertig zum Lesen und Drucken     |
| `chapters/`      | Quelltext der Lehreinheiten (LE00 Modul, LE01–LE13, Anhang)   |
| `handouts/`      | Handout und Übungsblatt (Teil A/B) je Lehreinheit             |
| `fonts/`         | Barlow Semi Condensed, die RWU-Hausschrift (SIL OFL)          |
| `tools/`         | Hilfsskripte (Literaturliste aus dem Buch, Prüfskripte)       |
| `material/`      | Live-Material zu einzelnen LE (LE 6: PPTX mit VBA, Notebook; LE 8: PPTX mit VBA, Bias-Rechner) |

## Skript, Folien, Handouts

- [Skript (A4)](pdf/WuZ_WissArbeiten_Skript.pdf) – vollständige Fassung für Lehrende:
  Theorie, Folieninhalte, Vorbereitung jedes Kunststücks, Ablauf der
  Doppelstunde, Handouts, Übungsblätter mit Erwartungshorizont
- [Folien (A5 quer)](pdf/WuZ_WissArbeiten_Folien.pdf) – was in der Stunde gezeigt wird,
  auch als [PPTX](pdf/WuZ_WissArbeiten_Folien.pptx) zum Präsentieren (ein Bild je Folie; in LE 6 zusätzlich die vier
  interaktiven Live-Folien mit Knöpfen, VBA-Einbau siehe `material/LE06/ANLEITUNG.md`)
- [Handouts und Übungsblätter (A4)](pdf/WuZ_WissArbeiten_Handouts.pdf) – Druckvorlage
  für die Studierenden, ohne Regie- und Lösungshinweise
- Skript und Folien kapitelweise, je Lehreinheit eine PDF zum Hochladen:
  [pdf/Skript_Kapitel/](pdf/Skript_Kapitel/), [pdf/Folien_Kapitel/](pdf/Folien_Kapitel/)
  (`LE00`–`LE13`, dazu Anhang und Literatur; erzeugt mit `make kapitel`)
- Getrennt zum Austeilen, je Lehreinheit eine PDF ([Übungsblätter](pdf/Uebungsblaetter/),
  [Zusammenfassungen](pdf/Zusammenfassungen/)):
  - Übungsblatt Teil A: zu Beginn der Stunde, verrät den Staunmoment nicht
  - Übungsblatt Teil B: nach dem Staunmoment (Reflexion, Hausaufgaben)
  - Übungsblatt Teil C: LE 4 die drei Quellen für die SIFT-Übung mit QR-Codes, LE 6
    Zusatzaufgaben (Abfüllanlage, Bayes-Mittelwert, Schlüssel, Quellen), LE 8 der
    Bias-Rechner (zwei vorgerechnete Beispiele, Lückentext für einen eigenen Bias)
  - LE 9 hat statt Teil C ein Material zu Teil A: das Faltraster A–P für den Staunmoment
    (`LE09_Material_Faltraster.pdf`, englisch `LE09_Material_Grid.pdf` mit HEAD und PINK)
  - Zusammenfassung (Handout): am Ende der Stunde
  - Sammeldateien: [alle Teil A](pdf/WuZ_WissArbeiten_Uebungsblaetter_A.pdf),
    [alle Teil B](pdf/WuZ_WissArbeiten_Uebungsblaetter_B.pdf),
    [alle Zusammenfassungen](pdf/WuZ_WissArbeiten_Zusammenfassungen.pdf)
- Englische Übungsblätter (Worksheets A/B) für LE 1–9, Worksheet C für LE 4 (SIFT-Quellen),
  LE 6 (Abfüllanlage, Bayes-Mittelwert, Schlüssel, Quellen), LE 8 (Bias-Rechner), dazu das Faltraster für LE 9 (`LE09_Material_Grid.pdf`),
  dazu englische Handouts (Zusammenfassungen) zu LE 5, 6, 8 und 9 (`LE0x_Handout.pdf`):
  [pdf/Worksheets_EN/](pdf/Worksheets_EN/), Quelltext in `handouts/en/`
- Englisches Skript und englische Folien, bisher LE 9 (Scientific Writing):
  [Script](pdf/WuZ_AcademicResearch_Script_EN.pdf), [Slides](pdf/WuZ_AcademicResearch_Slides_EN.pdf)
  (auch als [PPTX](pdf/WuZ_AcademicResearch_Slides_EN.pptx)); Quelltext `chapters/en/`, eingebunden über
  `text_en.tex` in `docu_en.tex` und `slides_en.tex` (`make script_en`, `make slides_en`)

## Die 13 Lehreinheiten

LE 6 (Statistik) umfasst zwei Doppelstunden, das Semester also 14 Termine.
Ihre Grafiken erzeugen `python3 tools/le06_figuren.py` und
`python3 tools/le06_live_figuren.py` (numpy, scipy, matplotlib) nach `figures/LE06_*.pdf`.

Zu LE 6 gibt es Live-Material in [material/LE06/](material/LE06/):

- `ZGS_Test_Bayes.pptx`: 36 editierbare Folien mit Sprechernotizen (Grenzwertsatz,
  Standardfehler, t-Test, Abfüllanlage mit Eichrecht, Bayes, Schlüssel, Quellen, Diamant),
  vier davon interaktiv (Würfel-Labor, Münze, Schlüsselsuche, Diamant) über das VBA-Modul
  `StatistikLive.bas`; Einbau in `ANLEITUNG.md`
- `ZGS_Test_Bayes.ipynb`: Colab-Notebook mit Schiebereglern zu allen Beispielen
- `abfuellung.csv`: die 20 Packungsgewichte (simuliert)
- neu bauen: `python3 tools/le06_live_figuren.py`,
  `$(PPTXPY) tools/le06_live_folien.py`, `python3 tools/le06_live_notebook.py`

Zu LE 8 gibt es den **Bias-Rechner** [material/LE08/bias_rechner.html](material/LE08/bias_rechner.html):
eine einzelne HTML-Datei, läuft offline in jedem Browser, auf Deutsch und Englisch (Umschalter oben,
oder `#en` an die Adresse hängen). Sie rechnet die sieben Schritte von
Übungsblatt Teil C bzw. Worksheet C mit (Bauchgefühl, Basisrate, Belege mit Bayes-Faktoren, Lücke, Gegenprobe,
Faktor bis 50 %) und enthält die beiden Beispiele des Blatts. Eingaben bleiben im Browser.

Dazu kommen die **Live-Folien** `material/LE08/Bias_Live.pptx` (Schachteln: Bias und Noise,
Bias-Rechner, Befund und Replikationen) mit dem Makro-Modul `BiasLive.bas`; Einbau in
[material/LE08/ANLEITUNG.md](material/LE08/ANLEITUNG.md), neu bauen mit
`$(PPTXPY) tools/le08_live_folien.py`. Sie stecken auch in der vollen Vorlesungs-PPTX.

Für die Bias-Jagd (LE 8, Übungsblatt A, Aufgabe 2) baut `make druck` eine **lokale Druckfassung**
nach `druck/` mit dem Zeitungsartikel (TECHBOOK) und einem Auszug aus Ward et al. (2017), deutsch und
englisch (Worksheet nur mit Studienauszug). Die Texte liegen in `handouts/material/LE08_*.tex` und
sind wie `druck/` per `.gitignore` nicht im öffentlichen Repo; die PDFs in `pdf/` zeigen nur QR-Codes.

| LE | Thema                              | Staunmoment                        | Kernbegriff                 |
|----|------------------------------------|------------------------------------|-----------------------------|
| 1  | Staunen als Erkenntnishaltung      | Ideomotor-Pendel                   | Prediction Error            |
| 2  | Die Forschungsfrage                | Das geheime Objekt                 | Operationalisierung         |
| 3  | Literaturrecherche                 | Kruskal Count                      | Suchstrategie               |
| 4  | Quellenkritik                      | Apophenie / Das letzte Abendmahl   | Apophenie / Bias            |
| 5  | Hypothesen und Falsifizierbarkeit  | Switchboard / Black Box            | Falsifikation               |
| 6  | Statistik: Signifikanztest und Bayes (2 Termine) | Monty Hall / Würfel | Standardfehler, Basisrate, Bayes-Faktor |
| 7  | Forschungsdesign                   | Kontrollierte Seilroutine          | Experimentelle Kontrolle    |
| 8  | Kognitive Verzerrungen             | Charpentier-Illusion               | Confirmation Bias           |
| 9  | Wissenschaftliches Schreiben       | Das Falten: FACH und PINK          | Präzision und Struktur      |
| 10 | Qualitative Methoden               | Das Patter                         | Intersubjektivität          |
| 11 | Datenanalyse und Interpretation    | Die unveränderliche Summe          | Determinismus               |
| 12 | Präsentation und Glaubwürdigkeit   | CRED-Strategien                    | Credibility Cues            |
| 13 | Wissenschaftsethik und Grenzarbeit | Boundary Work: Was verrät man?     | Forschungsethik             |

Abweichend vom Buch-Curriculum steht das Schreiben als LE 9 direkt nach den kognitiven Verzerrungen
(im Buch LE 11), damit die Seminararbeit parallel zu Datenerhebung und Auswertung wächst; Qualitative
Methoden und Datenanalyse rücken auf LE 10 und 11. Der Staunmoment von LE 9 ist das Falten (FACH und
PINK) aus dem Werkzeugkasten Staunen (Werkzeug 23); die Textbeispiele zu Communication, Peer-reviewed
Paper, Thesis und White Paper sind wörtliche Kurzzitate (gegen die Originale geprüft) oder als
konstruiert gekennzeichnet.

## Bauen

```
make            baut docu.pdf (Skript), slides.pdf (Folien), handouts.pdf
make script     nur das Skript
make slides     nur die Folien
make handouts   nur Handouts und Übungsblätter
make einzeln    Übungsblatt A, B und Zusammenfassung getrennt, je LE (make -j8 einzeln)
make english    englische Übungsblätter (LE 1–9) und Handouts LE 5, 6, 8, 9 nach pdf/Worksheets_EN/
make script_en  englisches Skript (docu_en.pdf), bisher LE 9
make slides_en  englische Folien (slides_en.pdf), bisher LE 9
make publish    baut alles und kopiert die PDFs nach pdf/
make clean      entfernt LaTeX-Hilfsdateien
```

Benötigt TeX Live mit latexmk, lualatex und biber. `make PDFTEX=1` baut mit
pdflatex und Latin Modern statt der RWU-Schrift.

## Aufbau

```
docu.tex (Skript, A4)    slides.tex (Folien, A5 quer)    handouts.tex (A4)
        \                         |                         /
         +------------- preamble.tex ----------------------+   Pakete, RWU-Farben und -Schrift, biblatex
         +------------- mathmacros.tex (+ -sl für Folien) -+   \bi, \ite, \defn, \nsl, \os, ...
         +------------- wuzmacros.tex ---------------------+   Staunbox, Vorbereitung, Ablauf, Handout, ...
         |
      text.tex  ->  chapters/LE00_modul.tex, LE01 ... LE13, Anhang_Material
                          \-> handouts/LEnn.tex (am Kapitelende im Skript)
```

Skript und Folien stammen aus denselben Dateien (wie im Projekt Embedded Computing):

- `\nsl{...}`: nur im Skript
- `\os{...}`: nur auf den Folien (meist `\os{\newpage}` = Folienwechsel)
- Umgebungen `vorbereitung`, `ablauf`, `lehrhinweis`: nur im Skript
- `handout`, `uebungsblatt` (Teil A), `uebungsblattb` (Teil B): im Skript und in `handouts.tex`

## Literatur

`refs.bib` wird aus den Bibliographien des Begleitbuchs erzeugt und enthält
nur die zitierten Einträge (mit Abstract):

```
python3 tools/refs_aus_buch.py [Pfad zum Buchordner]
```

Quellen, die nicht im Buch stehen, gehören in `refs_extra.bib`.

## Hinweis zur Geheimhaltung

Methoden kommerzieller und klassischer Zauberkunststücke (Switchboard, Chop
Cup, Seilroutine, Becherroutinen) sind hier bewusst nicht beschrieben. Für sie
gilt die Anleitung des Herstellers bzw. die Standardliteratur. Beschrieben ist,
was das Begleitbuch selbst offenlegt.
