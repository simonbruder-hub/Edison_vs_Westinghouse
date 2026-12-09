# Der Stromkrieg – Referat «Weltmacht USA» (FHNW)

Referat von Simon Bruder, Modul «Weltmacht USA» (Dozent: Stephan Schwarz), 10. Dezember 2026.

## Abgabe (`abgabe/`)

- `Handout_Stromkrieg_Bruder.pdf` – Handout im FHNW-Layout (2 Seiten Inhalt, 1 Seite Glossar, Tipps und Quellen) mit
  dem Schwerpunkt Edison gegen Tesla: Überblick mit Leitfrage und These, Edison und Tesla im Vergleich, Etappen, Gründe,
  Bedeutung für die USA mit Grafik, Mythen, «Und heute?», Fazit.
  Auf Endfassung gestellt: Verweise, deren Seite noch nicht nachgeschlagen ist, stehen ohne Seitenzahl (siehe
  Quellen-Checkliste). Am Schluss steht der Bildnachweis.
- `Handout_Stromkrieg_Overleaf.zip` – dasselbe Handout als LaTeX-Projekt. In Overleaf: «Neues Projekt → Projekt
  hochladen». Der Text steht in `main.tex`, die Quellen in `quellen.bib`.
- `Praesentation_Stromkrieg_Bruder.pptx` / `.pdf` – Präsentation für 10 Minuten (geplant 8:50, gut 1 Minute Reserve):
  13 Folien und 3 Folien Anhang
  (2 Quellenfolien, Bildnachweis) auf der Slidesgo-Vorlage «Reconstruction Era and the Gilded Age», mit Sprechernotizen und
  Animationen. Folie 1 zeigt den Stich von 1889 bildfüllend als Video, am Ende erscheint der Titel. Jede Überschrift
  ist eine Kernaussage. Übergänge: aus Schwarz ins Titelbild, Morph (Titelbild → These, Porträts → Systeme,
  Zeitstrahl), Galerie, Schwenken, Aufdecken; das Fazit steht wieder vor der leuchtenden Stadt. Folie 6 bindet das
  YouTube-Video «Tesla: Gegen den Strom» als Onlinevideo ein: abspielen von 0:00 bis 0:35 (braucht Internet;
  darunter der Link als Ersatz)
- `Praesentation_Stromkrieg_Bruder_mit_Diskussion.pptx` / `.pdf` – nur vorbereitet, eine Diskussion ist nicht
  geplant: dieselben Folien und nach dem Fazit eine Folie mit drei Fragen (17 Folien)
- `Ausarbeitung_Stromkrieg_lang.docx` – ausführliche Ausarbeitung (34 Quellen) zur eigenen Vorbereitung

Handout und Folien verwenden dieselben Quellennummern (IEEE nach dem FHNW-Leitfaden). Bewusst nur 14 Quellen:
1 Doku (das YouTube-Video), 5 Schriften (darunter Primärquellen von Edison und Tesla) und 8 Online-Quellen. Die lange
Ausarbeitung hat eine eigene Nummerierung und ihre eigenen, älteren Quellen.

Schriften der Folien: Libre Baskerville und Source Sans 3 (Google Fonts) vor dem Präsentieren installieren.
Morph, Animationen und Video laufen in PowerPoint 2019 oder Microsoft 365. Die PDFs zeigen den Endzustand jeder Folie.

## Vorbereitung (`vorbereitung/`)

- `Karteikarten_Stromkrieg.pdf` – 19 Karteikarten (A6, vier pro A4-Seite): Stichpunkte für die 13 Folien, drei
  Karten zur Diskussion und drei zur Aussprache der englischen Namen; dieselben Stichpunkte stehen als
  Sprechernotizen in der PowerPoint
- `Playbook_und_Vorbereitung_Stromkrieg.docx` – Ablauf Folie für Folie, Hinweise zu Video und Bildern, Checkliste,
  **Stand der Quellen** (Überblick; Einzelheiten in der Quellen-Checkliste), Prüfprotokoll, mögliche Fragen, Lese- und
  Schauliste
- `Uebungsheft_Stromkrieg.docx` / `.pdf` – zum Üben in der letzten Woche: die Geschichte in fünf Sätzen, was du
  verstanden haben musst, Kernsatz und Stichworte pro Folie, Hintergrundwissen (Personen, Jahreszahlen, Zahlen,
  Stolpersteine), Selbsttest, wahrscheinliche Fragen, was noch nachzulesen ist, Übungsplan bis zum 10. Dezember mit
  Zeitmarken
- `Erklaerdokument_Stromkrieg.pdf` – Drehbuch zur Präsentation im Stil der Folien (LaTeX): Titelbild, Inhalt, roter
  Faden und Ablauf; pro Folie eine Seite mit Bild, «Auf der Folie», «Ich sage», «Mögliche Fragen» und «Woher ich das
  weiss»; dazu Backup mit allen Quellen, Schwachstellen und ehrliche Antworten, Entscheide, Stand und Probeplan
- `Drehbuch_Stromkrieg.docx` / `.pdf` – ausformulierter Sprechtext pro Folie mit Regie ([Klick], [Pause]),
  Sprechzeit pro Folie und «Das musst du wissen»; Folie 6 mit START 0:00 und STOPP 0:35
- `Quellen_Checkliste_Stromkrieg.docx` / `.pdf` – für jede Quelle: was dort stehen muss, wo (Seite, PDF-Seite,
  Suchwort), Zeile in `main.tex`, Link und was danach zu ändern ist; erledigte Seitenzahlen erscheinen mit Haken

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
| `assets/portraets/` | optional: `edison.jpg`, `tesla.jpg` (gemeinfreie Fotos) und `nachweis.json` (`{"edison": "…", "tesla": "…"}`: Fotograf, Jahr, Lizenz, Fundort). Liegen sie vor, erscheinen die Fotos auf Folie 4 und 5 und im Bildnachweis; sonst stehen dort Buchstaben |
| `assets/video_poster.jpg` | Vorschaubild für das YouTube-Video auf Folie 6 (abgedunkelter Stich von 1889 mit Wiedergabe-Symbol) |
| `assets/westinghouse_schriftzug.png` | Schriftzug «The Westinghouse Electric Company» (spätes 19. Jahrhundert, aus logos-world.net) neben George Westinghouse auf Folie 4 |
| `scripts/titelvideo.py` | erzeugt aus dem Stich von 1889 `assets/titelvideo.mp4` (16:9, bildfüllend, mit Kamerafahrt), das erste Bild (`titelvideo_poster.jpg`) und das letzte (`titelvideo_ende.jpg`, für Folie 2 und das Fazit) |
| `scripts/praesentation_vorlage.py`, `animation.py` | füllt `assets/folien_struktur.pptx` und erzeugt beide Foliensätze samt Animationen und Video |
| `scripts/chart.js` | Grafik «Anteil an der Weltindustrieproduktion» für die Folien |
| `scripts/karten.py` | Karteikarten (Stichpunkte pro Folie), Aussprache-Liste und mögliche Fragen; Grundlage für Sprechernotizen, Karteikarten, Playbook und Übungsheft |
| `scripts/karteikarten.py` | druckbare Karteikarten (`vorbereitung/Karteikarten_Stromkrieg.pdf`); bricht ab und nennt die Karte, wenn ihr Text nicht mehr auf die Karte passt |
| `scripts/playbook.py`, `fhnw_docx.py` | Playbook im FHNW-Layout (`assets/vorlage_fhnw.docx`) |
| `scripts/uebungsheft.py` | Übungsheft im selben Layout; Stichworte und Fragen aus `karten.py` |
| `scripts/drehbuch.py` | Drehbuch; Zeiten und Überleitungen aus `karten.py`, zählt die Wörter pro Folie |
| `scripts/erklaerdokument.py` | Erklärdokument (LaTeX, braucht latexmk und pdftoppm): pro Folie Bild aus dem Folien-PDF, Beschreibung, Sprechtext und Fragen |
| `scripts/quellencheck.py` | Quellen-Checkliste; liest Zeilen und Stand aus `main.tex` und bricht ab, wenn eine offene Seitenzahl fehlt |
| `scripts/handout.js` | lange Ausarbeitung |

In den Skripten steht eine Quelle als `{schluessel}`; daraus wird beim Erzeugen die Nummer `[n]`. Eine Quelle, die im
Handout fehlt, lässt den Lauf der Folien abbrechen. So bleiben die Nummern überall gleich.

`assets/folien_struktur.pptx` enthält 25 Folien der Vorlage. Das Skript füllt zwölf davon, ergänzt die Folie «Blick
nach Europa», das Video auf Folie 6 und den Bildnachweis, lässt die übrigen weg und legt die Reihenfolge fest:
1 Titelbild (Video), 2 Kernthese und Leitfrage, 3 Weltindustrie, 4 Erfinder und Geldgeber, 5 Schaubild Gleichstrom
gegen Wechselstrom, 6 YouTube-Video «Tesla: Gegen den Strom», 7–8 Verlauf, 9 Gründe, 10 Europa, 11 Mythen (mit der
Karikatur von 1880), 12 «Und heute?», 13 Fazit, danach Quellen (2 Folien) und Bildnachweis. Die Fassung mit Diskussion hat nach dem Fazit eine zusätzliche
Folie mit drei Fragen. Für den Morph im Zeitstrahl enthält Folie 7 auch die Stationen von Folie 8 (rechts ausserhalb des
Bildes) und umgekehrt.

Die drei historischen Bilder stammen aus National Geographic History; die Bildnachweise stehen am Bild. Sie sind nur
für Vortrag und Handout im Unterricht gedacht.
