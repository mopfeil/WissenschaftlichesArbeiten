# Skript (docu.pdf), Folien (slides.pdf) und Handouts (handouts.pdf) bauen.
# Benoetigt TeX Live mit latexmk, lualatex und biber.
# Die RWU-Schrift Barlow Semi Condensed liegt in fonts/ und braucht lualatex;
# "make PDFTEX=1" baut mit pdflatex und Latin Modern.

ifdef PDFTEX
LATEXMK = latexmk -pdf -interaction=nonstopmode -halt-on-error
else
LATEXMK = latexmk -lualatex -interaction=nonstopmode -halt-on-error
endif

.PHONY: all script slides handouts einzeln english script_en slides_en kapitel publish druck clean

all: script slides handouts

script:
	$(LATEXMK) docu.tex

slides:
	$(LATEXMK) slides.tex

handouts:
	$(LATEXMK) handouts.tex

# Getrennte PDFs aus handouts.tex: Uebungsblatt Teil A zum Austeilen zu
# Stundenbeginn, Teil B nach dem Staunmoment, Zusammenfassung (Handout) fuer
# danach. Je Lehreinheit eine Datei plus je eine Sammeldatei mit allen 13. Parallel bauen mit "make -j8 einzeln".
LES     = 01 02 03 04 05 06 07 08 09 10 11 12 13
UEB     = $(patsubst %,pdf/Uebungsblaetter/LE%_Uebungsblatt_A.pdf,$(LES)) \
          $(patsubst %,pdf/Uebungsblaetter/LE%_Uebungsblatt_B.pdf,$(LES))
# Teil C gibt es fuer LE 4 (Material zum Austeilen), LE 6 (Zusatzaufgaben),
# LE 8 (Bias-Rechner) und LE 9 (Faltraster FACH/PINK)
UEB_C   = pdf/Uebungsblaetter/LE04_Uebungsblatt_C.pdf pdf/Uebungsblaetter/LE06_Uebungsblatt_C.pdf \
          pdf/Uebungsblaetter/LE08_Uebungsblatt_C.pdf pdf/Uebungsblaetter/LE09_Material_Faltraster.pdf
ZUS     = $(patsubst %,pdf/Zusammenfassungen/LE%_Zusammenfassung.pdf,$(LES))
SAMMEL  = pdf/WuZ_WissArbeiten_Uebungsblaetter_A.pdf pdf/WuZ_WissArbeiten_Uebungsblaetter_B.pdf \
          pdf/WuZ_WissArbeiten_Zusammenfassungen.pdf
HDEPS   = handouts.tex preamble.tex wuzmacros.tex refs.bib refs_extra.bib $(wildcard handouts/material/*.tex) $(wildcard handouts/material/LE*.pdf)
# $(call teil,jobname,LE-Nummer oder leer,uebunga|uebungb|handout,Ziel)
teil = $(LATEXMK) -outdir=build -jobname=$(1) \
	-usepretex='\def\wuzle{$(2)}\def\wuzteil{$(3)}$(5)' handouts.tex && \
	mkdir -p $(dir $(4)) && cp build/$(1).pdf $(4)

einzeln: $(UEB) $(UEB_C) $(ZUS) $(SAMMEL)

pdf/Uebungsblaetter/LE%_Uebungsblatt_A.pdf: handouts/LE%.tex $(HDEPS)
	$(call teil,LE$*_Uebungsblatt_A,$(patsubst 0%,%,$*),uebunga,$@)

pdf/Uebungsblaetter/LE%_Uebungsblatt_B.pdf: handouts/LE%.tex $(HDEPS)
	$(call teil,LE$*_Uebungsblatt_B,$(patsubst 0%,%,$*),uebungb,$@)

# LE 9: Teil C ist kein Uebungsblatt, sondern Material zu Teil A (Faltraster)
pdf/Uebungsblaetter/LE09_Material_Faltraster.pdf: handouts/LE09.tex $(HDEPS)
	$(call teil,LE09_Material,9,uebungc,$@)

pdf/Worksheets_EN/LE09_Material_Grid.pdf: handouts/en/LE09.tex $(HDEPS)
	$(call teil,LE09_Material_EN,9,uebungc,$@,\def\wuzsprache{en})

pdf/Uebungsblaetter/LE%_Uebungsblatt_C.pdf: handouts/LE%.tex $(HDEPS)
	$(call teil,LE$*_Uebungsblatt_C,$(patsubst 0%,%,$*),uebungc,$@)

pdf/Zusammenfassungen/LE%_Zusammenfassung.pdf: handouts/LE%.tex $(HDEPS)
	$(call teil,LE$*_Zusammenfassung,$(patsubst 0%,%,$*),handout,$@)

pdf/WuZ_WissArbeiten_Uebungsblaetter_A.pdf: handouts/*.tex $(HDEPS)
	$(call teil,Uebungsblaetter_A,,uebunga,$@)

pdf/WuZ_WissArbeiten_Uebungsblaetter_B.pdf: handouts/*.tex $(HDEPS)
	$(call teil,Uebungsblaetter_B,,uebungb,$@)

pdf/WuZ_WissArbeiten_Zusammenfassungen.pdf: handouts/*.tex $(HDEPS)
	$(call teil,Zusammenfassungen,,handout,$@)

# Englische Uebungsblaetter (Worksheets) aus handouts/en/, bisher LE 1-9
LES_EN  = 01 02 03 04 05 06 07 08 09
UEB_EN  = $(patsubst %,pdf/Worksheets_EN/LE%_Worksheet_A.pdf,$(LES_EN)) \
          $(patsubst %,pdf/Worksheets_EN/LE%_Worksheet_B.pdf,$(LES_EN)) \
          pdf/Worksheets_EN/LE04_Worksheet_C.pdf pdf/Worksheets_EN/LE06_Worksheet_C.pdf \
          pdf/Worksheets_EN/LE08_Worksheet_C.pdf pdf/Worksheets_EN/LE09_Material_Grid.pdf \
          pdf/Worksheets_EN/LE05_Handout.pdf pdf/Worksheets_EN/LE06_Handout.pdf \
          pdf/Worksheets_EN/LE08_Handout.pdf pdf/Worksheets_EN/LE09_Handout.pdf

english: $(UEB_EN)

pdf/Worksheets_EN/LE%_Worksheet_A.pdf: handouts/en/LE%.tex $(HDEPS)
	$(call teil,LE$*_Worksheet_A,$(patsubst 0%,%,$*),uebunga,$@,\def\wuzsprache{en})

pdf/Worksheets_EN/LE%_Worksheet_B.pdf: handouts/en/LE%.tex $(HDEPS)
	$(call teil,LE$*_Worksheet_B,$(patsubst 0%,%,$*),uebungb,$@,\def\wuzsprache{en})

# Python mit python-pptx fuer die PPTX-Fassung der Folien (ein Bild je Seite)
PPTXPY ?= $(HOME)/.local/share/lecture-tools/venv/bin/python

pdf/Worksheets_EN/LE%_Worksheet_C.pdf: handouts/en/LE%.tex $(HDEPS)
	$(call teil,LE$*_Worksheet_C,$(patsubst 0%,%,$*),uebungc,$@,\def\wuzsprache{en})

# englische Handouts (bisher LE 5, 6, 8 und 9)
pdf/Worksheets_EN/LE%_Handout.pdf: handouts/en/LE%.tex $(HDEPS)
	$(call teil,LE$*_Handout,$(patsubst 0%,%,$*),handout,$@,\def\wuzsprache{en})

# Englisches Skript und englische Folien (bisher nur LE 9), aus
# docu_en.tex / slides_en.tex mit den Kapiteln in text_en.tex
script_en:
	$(LATEXMK) docu_en.tex

slides_en:
	$(LATEXMK) slides_en.tex

# Skript und Folien kapitelweise (LE00-LE13, Anhang, Literatur) zum Hochladen,
# geschnitten aus docu.pdf und slides.pdf anhand der Seitenzahlen in der .toc
kapitel: script slides
	rm -rf pdf/Skript_Kapitel pdf/Folien_Kapitel
	python3 tools/kapitel_pdfs.py docu pdf/Skript_Kapitel Skript
	python3 tools/kapitel_pdfs.py slides pdf/Folien_Kapitel Folien

# Kopiert die PDFs nach pdf/ (versionierte Fassungen, verlinkt in README.md)
publish: all einzeln english kapitel script_en slides_en
	cp docu.pdf pdf/WuZ_WissArbeiten_Skript.pdf
	cp docu_en.pdf pdf/WuZ_AcademicResearch_Script_EN.pdf
	cp slides_en.pdf pdf/WuZ_AcademicResearch_Slides_EN.pdf
	$(PPTXPY) tools/pdf2pptx.py slides_en.pdf pdf/WuZ_AcademicResearch_Slides_EN.pptx
	$(PPTXPY) tools/pptx_kapitel.py pdf/WuZ_AcademicResearch_Slides_EN.pptx slides_en.toc
	cp slides.pdf pdf/WuZ_WissArbeiten_Folien.pdf
	$(PPTXPY) tools/pdf2pptx.py slides.pdf pdf/WuZ_WissArbeiten_Folien.pptx
	$(PPTXPY) tools/pptx_live_einfuegen.py pdf/WuZ_WissArbeiten_Folien.pptx \
	  material/LE06/ZGS_Test_Bayes.pptx material/LE08/Bias_Live.pptx slides.pdf
	$(PPTXPY) tools/pptx_kapitel.py pdf/WuZ_WissArbeiten_Folien.pptx slides.toc
	cp handouts.pdf pdf/WuZ_WissArbeiten_Handouts.pdf

# Lokale Druckfassung mit urheberrechtlich geschuetzten Volltexten (LE 8:
# Zeitungsartikel und Studie zur Bias-Jagd). Landet in druck/ (nicht im Repo);
# die Texte liegen in handouts/material/LE08_*.tex (ebenfalls nicht im Repo).
druck: handouts/LE08.tex handouts/en/LE08.tex $(HDEPS)
	$(call teil,LE08_Uebungsblatt_A_Druck,8,uebunga,druck/LE08_Uebungsblatt_A_mit_Texten.pdf,\def\wuzdruck{})
	$(call teil,LE08_Worksheet_A_Druck,8,uebunga,druck/LE08_Worksheet_A_with_texts.pdf,\def\wuzsprache{en}\def\wuzdruck{})

clean:
	latexmk -c docu.tex slides.tex handouts.tex docu_en.tex slides_en.tex
	rm -rf build
