# Live-Folien LE 8 mit VBA einrichten

Drei Folien in `Bias_Live.pptx` sind interaktiv, wenn das Makro-Modul
`BiasLive.bas` eingebaut ist:

| Folie | Titel | Was passiert |
|---|---|---|
| 2 | Live: Drei Schachteln – Bias und Noise | Strichliste per Klick („ja +1“, „nein +1“); Schätzungen des Stapelgewichts eintippen (mehrere Zahlen durch Leerzeichen getrennt); Punkte auf der Gewichtsachse, Mittelwert, Band ± eine Standardabweichung (Noise), Waage bei 56 g |
| 3 | Live: Der Bias-Rechner | Beispiel Mitbewohnerin voreingestellt. Basisrate, Bauchgefühl, jeder Beleg-Text und jedes x und y sind anklickbar (Eingabefeld); Belege ein- und ausschalten; Balken Bauchgefühl, Bauchrechnung (Chance 1 : 1, nur F > 1) und Rechnung mit Gegenprobe-Band; Infokasten mit G, Chance nachher, Lücke, Gegenprobe, Faktor bis 50 %. „Leeren“ für ein Beispiel aus dem Hörsaal |
| 4 | Live: Ein Befund und seine Replikationen | Basisrate 1, 10 oder 50 von 100; Belege anklicken (signifikant mit vorab festgelegtem Maß ×7, 1 von 12 Maßen ×1,74, Zeitungsbericht ×1, Replikation signifikant ×16 bzw. nicht signifikant ×0,21); ein Balken je Schritt, die Kette der Faktoren im Infokasten |

Dieselben drei Folien stecken auch in der vollen Vorlesungsfassung
`pdf/WuZ_WissArbeiten_Folien.pptx`, jeweils direkt hinter der passenden Folie
(„Was ist passiert?“ mit der Strichliste, „Beispiel 1: Woher kommen die 80 %?“,
„Auflösung: Was danach geschah“). `make publish` fügt sie zusammen mit den
LE-6-Folien über `tools/pptx_live_einfuegen.py` ein.

## Einmalig einrichten (PowerPoint für Windows)

1. `Bias_Live.pptx` (oder die volle Vorlesungs-PPTX) öffnen.
2. **Alt + F11** öffnet den VBA-Editor.
3. **Datei → Datei importieren …** → `BiasLive.bas` wählen. In der vollen
   Vorlesungs-PPTX zusätzlich `material/LE06/StatistikLive.bas` importieren; die
   beiden Module vertragen sich.
4. In PowerPoint **Alt + F8** → Makro `BiasEinrichten` → Ausführen. Es verbindet jeden
   Knopf (Formen mit Namen `btn…`) mit dem gleichnamigen Makro, auch die von LE 6.
5. **Datei → Speichern unter** → **PowerPoint-Präsentation mit Makros (*.pptm)**.

Beim Öffnen der `.pptm` „Inhalt aktivieren“ wählen.

## Benutzen

Die Knöpfe reagieren nur im **Vortragsmodus** (F5). Zahlen werden in kleinen
Eingabefenstern abgefragt; Komma und Punkt gehen beide. „Abbrechen“ lässt den Wert
unverändert. Der Zustand bleibt erhalten, bis Sie zurücksetzen oder PowerPoint schließen.
Auf der Bias-Rechner-Folie stehen vor dem ersten Klick die Beispielwerte, die Balken
erscheinen beim ersten Klick (z. B. auf „Beispiel“).

„Zufallsdaten“ auf der Schachtel-Folie erzeugt 20 erfundene Schätzungen zum
Ausprobieren vor der Stunde; vor der Vorlesung „Zurücksetzen“.

## Wenn etwas nicht geht

- **„Form … nicht gefunden“**: Namen im Auswahlbereich (Alt + F10) prüfen. Die Makros
  brauchen `boxFeld`, `boxDot01`–`boxDot80`, `boxMittel`, `boxMittelLab`, `boxBand`,
  `boxStrich`, `boxInfo`, `brFeld`, `brF1`–`brF5`, `brCh1`–`brCh5`, `brBarGut`,
  `brBarBauch`, `brBarRech`, `brValGut`, `brValBauch`, `brValRech`, `brBand`, `brInfo`,
  `repFeld`, `repBar1`–`repBar8`, `repPct1`–`repPct8`, `repLab1`–`repLab8`, `repInfo`
  und die Knöpfe `btn…`.
- **Import meldet Fehler oder alles steht in einer Zeile** (Unix-Zeilenenden, z. B. nach
  dem Weg über die Dropbox): alles ab der Zeile nach `Attribute VB_Name = …` kopieren,
  im VBA-Editor Einfügen → Modul, Text einfügen.
- **Klick tut nichts**: `BiasEinrichten` noch einmal ausführen; Makros aktiviert?
- **Die Folie aktualisiert sich nicht sichtbar**: einmal weiter- und zurückblättern.

Ohne Makros: der Bias-Rechner im Browser, `bias_rechner.html`.

## Hinweis

Die Makros sind nicht in PowerPoint selbst getestet, weil sie unter Linux erstellt wurden.
Die Zahlen sind in Python nachgerechnet, die Formen per Skript geprüft. Bitte vor der
Vorlesung einmal durchklicken.
