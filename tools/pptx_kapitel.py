#!/usr/bin/env python3
"""Kapitelmarken (PowerPoint-Abschnitte) in eine Folien-PPTX einbauen.

Usage: pptx_kapitel.py folien.pptx job.toc [chapter|section|auto]

folien.pptx  die von pdf2pptx.py erzeugte (und ggf. von
             pptx_live_einfuegen.py ergänzte) Fassung, wird überschrieben
job.toc      slides.toc bzw. slides_en.toc; die Seitenzahl im
             Inhaltsverzeichnis ist die physische PDF-Seite
Ebene        chapter: ein Abschnitt je Lehreinheit; section: ein Abschnitt
             je Unterkapitel (9.1, 9.2, ...); auto (Standard): chapter, bei
             nur einer Lehreinheit (englische Fassung) section

In PowerPoint erscheinen die Abschnitte in der Miniaturleiste und in der
Foliensortierung; dort lassen sie sich zuklappen und anspringen.

Folien aus der PDF sind Bildfolien (genau ein Bild); eingefügte Live-Folien
haben andere Formen und gehören zum Abschnitt der Folie davor.
"""
import re
import sys
import uuid
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

pptx, toc = Path(sys.argv[1]), Path(sys.argv[2])
ebene = sys.argv[3] if len(sys.argv) > 3 else "auto"

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
SECTION_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"


def tex2text(s):
    s = re.sub(r"\\numberline\s*\{[^}]*\}", "", s)
    s = s.replace("---", "—").replace("--", "–").replace("~", " ")
    s = re.sub(r"\\[a-zA-Z@]+\s*", "", s)
    return re.sub(r"\s+", " ", s.replace("{", "").replace("}", "")).strip()


eintraege = []  # (art, titel, seite, anker)
for m in re.finditer(r"\\contentsline \{(chapter|section)\}\{(.*)\}\{(\d+)\}\{([^}]*)\}%",
                     toc.read_text(encoding="utf-8")):
    art, titel, seite, anker = m.groups()
    eintraege.append((art, tex2text(titel), int(seite), anker))

kapitel = [e for e in eintraege if e[0] == "chapter" and e[3].startswith("chapter.")]
if ebene == "auto":
    ebene = "section" if len(kapitel) == 1 else "chapter"
englisch = "_en" in toc.stem

marken = [("Title and contents" if englisch else "Titel und Inhalt", 1)]
for art, titel, seite, anker in eintraege:
    if art == "chapter" and anker.startswith("chapter."):
        n = anker.split(".")[1]
        name = f"{'Unit' if englisch else 'LE'} {n} · {titel}"
        if ebene == "section":
            name = f"{n} {titel}"
        marken.append((name, seite))
    elif art == "chapter":  # Literatur / References
        marken.append((titel, seite))
    elif ebene == "section" and art == "section":
        marken.append((f"{anker.split('.', 1)[1]} {titel}", seite))

prs = Presentation(pptx)
# PDF-Seite je Folie: Bildfolien zählen hoch, Live-Folien erben die Seite
seiten, seite = [], 0
for slide in prs.slides:
    shapes = list(slide.shapes)
    if len(shapes) == 1 and shapes[0].shape_type == MSO_SHAPE_TYPE.PICTURE:
        seite += 1
    seiten.append(max(seite, 1))

ids = [s.slide_id for s in prs.slides]
gruppen = []
for i, (name, start) in enumerate(marken):
    ende = marken[i + 1][1] if i + 1 < len(marken) else 10**9
    sl = [sid for sid, s in zip(ids, seiten) if start <= s < ende]
    if sl:
        gruppen.append((name, sl))
assert sum(len(g) for _, g in gruppen) == len(ids), "nicht alle Folien zugeordnet"

pres = prs.part._element
extlst = pres.find(f"{{{P}}}extLst")
if extlst is None:
    extlst = etree.SubElement(pres, f"{{{P}}}extLst")
for ext in extlst.findall(f"{{{P}}}ext"):
    if ext.get("uri") == SECTION_URI:
        extlst.remove(ext)
ext = etree.Element(f"{{{P}}}ext", uri=SECTION_URI)
extlst.insert(0, ext)
lst = etree.SubElement(ext, f"{{{P14}}}sectionLst", nsmap={"p14": P14})
for name, sl in gruppen:
    sec = etree.SubElement(lst, f"{{{P14}}}section",
                           name=name, id="{" + str(uuid.uuid4()).upper() + "}")
    sids = etree.SubElement(sec, f"{{{P14}}}sldIdLst")
    for sid in sl:
        etree.SubElement(sids, f"{{{P14}}}sldId", id=str(sid))

prs.save(pptx)
for name, sl in gruppen:
    print(f"{len(sl):4d}  {name}")
