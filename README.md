# Der Stromkrieg – Referat «Weltmacht USA» (FHNW)

Referat von Simon Bruder, Modul «Weltmacht USA» (Dozent: Stephan Schwarz), 10. Dezember 2026.

## Abgabe (`abgabe/`)

- `Handout_Stromkrieg_Bruder.pdf` – Handout im FHNW-Layout (2 Seiten Inhalt, 1 Seite Glossar, Tipps und Quellen) mit
  dem Schwerpunkt Edison gegen Tesla: Überblick mit Leitfrage und These, Edison und Tesla im Vergleich, Etappen, Gründe,
  Bedeutung für die USA mit Grafik, Mythen, «Und heute?», Fazit.
  Rote «S. ?» markieren Seitenzahlen, die noch nachzutragen sind.
- `Handout_Stromkrieg_Overleaf.zip` – dasselbe Handout als LaTeX-Projekt. In Overleaf: «Neues Projekt → Projekt
  hochladen». Der Text steht in `main.tex`, die Quellen in `quellen.bib`.
- `Praesentation_Stromkrieg_Bruder.pptx` / `.pdf` – Präsentation für 10 Minuten: 11 Folien und 5 Folien Anhang
  (Quellen, Bildnachweis) auf der Slidesgo-Vorlage «Reconstruction Era and the Gilded Age», mit Sprechernotizen,
  Animationen und einem kurzen Video auf Folie 1. Aufbau nach Typ B (Geschichte): Einstieg mit Kernthese, Ausgangslage
  und Relevanz, Hauptteil, Belege und Auswirkungen, Fazit mit Diskussionsfrage. Jede Überschrift ist eine Kernaussage;
  Übergänge nur «Verblassen» und «Schieben» (0,4–0,6 s)
- `Praesentation_Stromkrieg_Bruder_mit_Diskussion.pptx` / `.pdf` – dieselben Folien; auf Folie 11 stehen drei
  Diskussionsfragen statt einer, die möglichen Antworten in den Notizen
- `Ausarbeitung_Stromkrieg_lang.docx` – ausführliche Ausarbeitung (34 Quellen) zur eigenen Vorbereitung

Handout und Folien verwenden dieselben Quellennummern (IEEE nach dem FHNW-Leitfaden, 26 Quellen, darunter
Primärquellen von Edison und Tesla). Die lange
Ausarbeitung hat eine eigene Nummerierung.

Schriften der Folien: Libre Baskerville und Source Sans 3 (Google Fonts) vor dem Präsentieren installieren.
Animationen und Video laufen in PowerPoint 2019 oder Microsoft 365. Die PDFs zeigen den Endzustand jeder Folie.

## Vorbereitung (`vorbereitung/`)

- `Karteikarten_Stromkrieg.pdf` – 17 Karteikarten (A6, vier pro A4-Seite): Stichpunkte für die 11 Folien, drei Karten
  zur Diskussion und drei zur Aussprache der englischen Namen; dieselben Stichpunkte stehen als Sprechernotizen in der
  PowerPoint
- `Playbook_und_Vorbereitung_Stromkrieg.docx` – Ablauf Folie für Folie, Hinweise zu Video und Bildern, Checkliste,
  **Stand der Quellen** (was geprüft ist und was noch zu prüfen ist), Prüfprotokoll, mögliche Fragen, Lese- und
  Schauliste mit Zeitplan

Gelb markierte Stellen im Literaturverzeichnis der langen Ausarbeitung sind Platzhalter, die noch ergänzt werden müssen.

## Lokaler Ordner ohne GitHub

`Stromkrieg_aktualisieren.cmd` doppelklicken (Windows). Das Skript lädt die Ordner `abgabe` und `vorbereitung`
nach `C:\Users\simon\OneDrive - FHNW\7EIT\wusa\Stromkrieg_Referat` und legt sich beim ersten Lauf selbst dort ab.
Danach genügt ein Doppelklick im Ordner, um die neueste Version zu holen. Selbst geänderte Dateien werden vorher
nach `_Sicherung\<Datum>` kopiert. Kein Git nötig. Weil das Repository privat ist, öffnet das Skript den Download im
Browser (dort bei GitHub angemeldet sein); nach dem Download Enter drücken, dann übernimmt es die ZIP-Datei aus dem
Ordner «Downloads».

## Neu erzeugen

```bash
bash scripts/bauen.sh
```

Voraussetzungen: TeX Live mit `latexmk` und `biber` (oder Overleaf), Node.js mit den Paketen `docx` und `playwright`
(Chromium, nur für die Grafik der Folien), Python 3 mit `python-pptx`, `lxml`, `numpy` und `Pillow`, `ffmpeg` (nur für
das Video), die beiden Schriften und für die PDFs der Folien LibreOffice.

| Datei | Zweck |
| --- | --- |
| `latex/handout/main.tex`, `einstellungen.tex`, `quellen.bib`, `bilder/` | Handout; die Reihenfolge der Quellen im Text legt die Nummern fest |
| `scripts/quellen.json` | alle Quellen im IEEE-Format für Folien, Playbook und Ausarbeitung (dieselben Schlüssel wie in `quellen.bib`) |
| `scripts/quellen.py` | liest die Reihenfolge aus `main.tex`; `python3 scripts/quellen.py` prüft, ob alle Schlüssel übereinstimmen |
| `assets/portraets/` | optional: `edison.jpg`, `tesla.jpg` (gemeinfreie Fotos) und `nachweis.json` (`{"edison": "…", "tesla": "…"}`: Fotograf, Jahr, Lizenz, Fundort). Liegen sie vor, erscheinen die Fotos auf Folie 2 und im Bildnachweis; sonst stehen dort Buchstaben |
| `assets/westinghouse_schriftzug.png` | Schriftzug «The Westinghouse Electric Company» (spätes 19. Jahrhundert) neben George Westinghouse auf Folie 2 |
| `scripts/titelvideo.py` | erzeugt `assets/titelvideo.mp4` und das Standbild aus dem Stich von 1889 |
| `scripts/praesentation_vorlage.py`, `animation.py` | füllt `assets/folien_struktur.pptx` und erzeugt beide Foliensätze samt Animationen und Video |
| `scripts/chart.js` | Grafik «Anteil an der Weltindustrieproduktion» für die Folien |
| `scripts/karten.py` | Karteikarten (Stichpunkte pro Folie) und Aussprache-Liste; Grundlage für Sprechernotizen, Karteikarten und Playbook |
| `scripts/karteikarten.py` | druckbare Karteikarten (`vorbereitung/Karteikarten_Stromkrieg.pdf`) |
| `scripts/playbook.py`, `fhnw_docx.py` | Playbook im FHNW-Layout (`assets/vorlage_fhnw.docx`) |
| `scripts/handout.js` | lange Ausarbeitung |

In den Skripten steht eine Quelle als `{schluessel}`; daraus wird beim Erzeugen die Nummer `[n]`. Eine Quelle, die im
Handout fehlt, lässt den Lauf der Folien abbrechen. So bleiben die Nummern überall gleich.

`assets/folien_struktur.pptx` enthält 25 Folien der Vorlage. Das Skript füllt elf davon, ergänzt die Folie «Blick nach
Europa», eine vierte Quellenfolie und den Bildnachweis, lässt die übrigen weg und legt die Reihenfolge fest:
1 Einstieg mit Video und Kernthese, 2 Erfinder und Geldgeber, 3 Weltindustrie, 4 Schaubild Gleichstrom gegen
Wechselstrom, 5–6 Verlauf, 7 Gründe, 8 Europa, 9 Mythen (mit der Karikatur von 1880), 10 «Und heute?», 11 Fazit und
Diskussion, danach Quellen (4 Folien) und Bildnachweis. Die Fassung mit Diskussion unterscheidet sich nur auf Folie 11.

Die drei historischen Bilder stammen aus National Geographic History; die Bildnachweise stehen am Bild. Sie sind nur
für Vortrag und Handout im Unterricht gedacht.
