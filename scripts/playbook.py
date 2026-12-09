"""Playbook für die Präsentation, Stand der Quellen und Vorbereitungsliste (FHNW-Layout).

Aufruf: python3 scripts/playbook.py   → vorbereitung/Playbook_und_Vorbereitung_Stromkrieg.docx
Quellennummern: {schluessel} wird zu [n], mit denselben Nummern wie in Handout und Folien.
"""
from fhnw_docx import PB, ROOT, build, heading, items, para, table
from karten import AUSSPRACHE, FRAGEN, HAUPTTEIL, KARTEN, TIPPS_AUSSPRACHE
from quellen import gemeinsame_zitate, offene_seitenzahlen

Z = gemeinsame_zitate()
T = Z.text


def zeilen(rows):
    return [[T(zelle) for zelle in row] for row in rows]


def punkte(lst, letters=False):
    return items([T(x) for x in lst], letters=letters)


b = []
b.append(para('Der Stromkrieg – Playbook für die Präsentation', b=True, sz=36, jc='center', after=60))
b.append(para('10 Minuten (geplant 8:50, gut 1 Minute Reserve) · 13 Folien und Anhang · 10. Dezember 2026', jc='center', after=240))

b.append(heading('Deine Kernbotschaft'))
b.append(para('Edison gegen Tesla: Nicht der berühmtere Erfinder gewann, sondern das billigere System mit dem stärkeren '
              'Geldgeber – Teslas Wechselstrom, finanziert von Westinghouse. Edisons Sicherheitsbedenken waren echt, '
              'entschieden haben Kosten und Kapital. Billiger Strom und Grosskonzerne machten die USA zur Industriemacht.',
              after=200))

b.append(heading('Ablauf: Folie für Folie'))
ablauf = []
for nr, key in enumerate(HAUPTTEIL, 1):
    k = KARTEN[key]
    ablauf.append([k['zeit'], f'{nr} {k["folie"]}', ' · '.join(T(x) for x in k['punkte'][:2]), k['weiter']])
ablauf.append(['–', '14–16 Anhang', 'Quellen und Bildnachweis. Nur zeigen, wenn jemand danach fragt.', ''])
b.append(table(ablauf, [1050, 1700, 4452, 2050], head=['Zeit', 'Folie', 'Kern (ausführlich: Karteikarte)', 'Überleitung'],
               sz=18))
b.append(para('Aufbau: Jede Überschrift ist eine Kernaussage. 1 Titelbild, 2 Kernthese und Leitfrage, 3 Relevanz, '
              '4 Erfinder und Geldgeber, 5–10 Hauptteil mit dem Video auf Folie 6, 11–12 Belege und Auswirkungen, '
              '13 Fazit. '
              'Übergänge mit Bedeutung: aus Schwarz ins Titelbild; Morph, wo etwas weitergeht (das Titelbild schrumpft '
              'zur These, Edison und Tesla wandern zu ihren Systemen, der Zeitstrahl rollt weiter); Galerie zu den '
              'Porträts, Schwenken zum Zeitstrahl und nach Europa, Aufdecken zu den Mythen; zum Fazit wieder durch '
              'Schwarz vor die leuchtende Stadt.', sz=18, after=120))
b.append(para('Die Karteikarten stehen als Sprechernotizen in der PowerPoint (Ansicht → Notizen) und druckfertig in '
              '«Karteikarten_Stromkrieg.pdf» (A6, vier pro Seite; an den gestrichelten Linien schneiden).', sz=18,
              after=200))

b.append(heading('Video und Bilder'))
b.append(punkte([
    '**Video auf Folie 1:** Es steckt in der PowerPoint-Datei (MP4, 11 Sekunden, ohne Ton), füllt den ganzen '
    'Bildschirm und startet mit dem ersten Klick. Die Kamera fährt langsam heran, das Bild wird dunkel, dann gehen die '
    'Lampen nacheinander an; zum Schluss erscheint der Titel. Kamerafahrt und Abdunkeln sind eine eigene Bearbeitung '
    'und stehen so im Bildnachweis.',
    '**Vorher testen:** Spiele die Folie einmal am Präsentationsrechner ab. Startet das Video nicht, klickst du weiter; '
    'das Bild bleibt stehen. Im PDF ist nur das Standbild zu sehen.',
    '**YouTube-Video auf Folie 6: START 0:00, STOPP 0:35.** «Tesla: Gegen den Strom» {video} ist als Onlinevideo '
    'eingebunden (https://youtu.be/nQBeuDoOgL8) und läuft nur mit Internet im Raum. Klick direkt auf das Video, nicht '
    'auf die Leertaste. Die Adresse ist auf 0:00 bis 0:35 eingestellt; manche PowerPoint-Versionen beachten das Ende '
    'nicht. Dann klickst du bei 0:35 aufs Video und gehst weiter. Startet es nicht oder kommt vorher Werbung, lässt du '
    'es weg und sagst nur den ersten Satz der Karte; die Zeit steckt in der Reserve.',
    '**Ist das Video sinnvoll eingebunden?** Ja, als Beispiel, nicht als Beleg. Der Ausschnitt erklärt den Motor nicht, '
    'sondern erzählt Teslas Geschichte heldenhaft. Darum sagst du die Tatsache vorher selbst (Drehfeldmotor 1888 '
    '{kaick}), kündigst den Film an («Wie Filme das erzählen, zeigen 35 Sekunden») und ordnest ihn danach ein («Filme '
    'machen aus Tesla gern einen Helden»). Dieser Satz führt zu den Mythen auf Folie 11. Mit zwei Sätzen passt der Clip '
    'in das Zeitfenster 2:55–3:45. Mehr als 35 Sekunden lohnen sich nicht: Ein längerer Film frisst die Reserve.',
    '**Am Vortag oder früh im Raum testen:** Folie 6 am Präsentationsrechner abspielen. Startet das Video bei 0:00? '
    'Kommt Werbung? Hält es bei 0:35 an? Ist der Ton laut genug?',
    '**Falls PowerPoint das Video nicht anzeigt:** Vorschaubild löschen und neu einfügen: Einfügen → Video → '
    '«Onlinevideo» → Adresse oben. Ohne Internet geht es nur mit einer MP4-Datei (Einfügen → Video → «Dieses '
    'Gerät») und nur, wenn du das Video legal herunterladen darfst.',
    '**Bilder:** Die drei Bilder stammen aus National Geographic History («Edison and Tesla», Juli/August 2016); die '
    'Bildnachweise stehen direkt am Bild, auf der letzten Folie und am Schluss des Handouts. National Geographic ist nur '
    'die Herkunft der Bilder, keine Quelle für Aussagen. Im Handout stehen Karikatur und Hinrichtung; das Nachtbild von '
    '1889 ist auf Folie 1. Für Vortrag und Handout im Unterricht ist das mit Bildnachweis üblich. '
    'Stelle Folien und Handout aber nicht öffentlich ins Netz: Die Rechte an den Aufnahmen liegen bei den Agenturen.',
    ('**Porträts und Schriftzug:** Auf Folie 4 stehen Fotos von Edison und Tesla (per Morph wandern sie auf Folie 5 '
     'zu ihren Systemen) und neben George Westinghouse der Schriftzug seiner Firma aus dem späten 19. Jahrhundert '
     '(logos-world.net; Nachweis auf der Folie «Bildnachweis»).'
     if (ROOT / 'assets' / 'portraets' / 'edison.jpg').exists()
     else '**Porträts:** Auf Folie 4 stehen noch Buchstaben. Sobald die Fotos in assets/portraets liegen, setzt das '
          'Skript sie ein (siehe README).'),
], letters=False))
b.append(para('', after=100))

b.append(heading('Version mit Diskussion'))
b.append(para('Eine Diskussion ist nicht geplant; die Hauptfassung endet mit dem Fazit. Die Datei «…_mit_Diskussion» '
              'ist nur vorbereitet: Nach dem Fazit folgt eine Folie mit drei Fragen (Angst als Werbung, Tesla als '
              'Kultfigur, Standardkriege heute). Die möglichen Antworten erscheinen per Klick und stehen auf den '
              'Karteikarten «Diskussion 1–3».', after=200))

b.append(heading('Checkliste'))
b.append(punkte([
    'Lerne pro Folie nur den Kernsatz (Übungsheft, Abschnitt 3), nicht die ganzen Notizen. Lies die Folien nicht vor.',
    'Übe dreimal laut mit Stoppuhr. Ziel: rund 8:50, dann bleibt gut eine Minute Reserve. Wirst du zu lang, kürzt '
    'du zuerst das Video, dann bei Folie 3 (nur 1913, ohne Fabrikzahlen), bei Folie 10 (nur Lauffen–Frankfurt) und bei '
    'Folie 12 (nur Steckdose und Con Edison).',
    'Klicks: Video (Folie 1; der Titel erscheint von selbst), Kennzahl (3), Geldgeber (4), Wechselstrom und Merksatz '
    '(5), YouTube-Video (6, direkt auf das Video klicken, bei 0:35 nochmals, falls es nicht anhält), Europa (10), '
    'Mythen (11), Fazit '
    '(13). Alles andere läuft '
    'von selbst. Morph, Animationen und Video '
    'funktionieren nur in PowerPoint 2019 oder Microsoft 365; einmal am Präsentationsrechner durchklicken.',
    'Diese Zahlen müssen sitzen: 1882, 1884, 1888, 1890, 1891, 1892, 1893, 1896 · 175 km · 399’000 gegen 554’000 '
    'Dollar · 32 % · 5 % → 78 % · 2007.',
    'Aussprache der englischen Namen: Liste unten und auf den letzten drei Karteikarten. Einmal laut durchgehen.',
    'Installiere die Schriften Libre Baskerville und Source Sans 3 (kostenlos bei Google Fonts) und nimm zusätzlich '
    'das PDF der Folien mit. Im PDF sehen die Folien auf jedem Computer richtig aus.',
    'Handout: einmal schwarz-weiss ausdrucken und prüfen, ob Bilder und Grafik lesbar sind. Verteile es erst nach dem '
    'Vortrag, sonst lesen alle statt zuzuhören.',
    'Wenn du den Faden verlierst: zurück zur Leitfrage.',
], letters=False))
b.append(PB)

b.append(heading('Quellen: bewusst wenige'))
b.append(para('Handout und Folien stützen sich auf 14 Quellen: 1 Doku, 5 Schriften und 8 Online-Quellen. Nach dem Kürzen '
              'sind drei Online-Quellen wieder dazugekommen, weil sie zentrale Aussagen sicher belegen: das '
              'US-Energieministerium (Kostenvergleich Chicago 1893, Buffalo 1896, Gleichstrom heute) und zwei Artikel der '
              'Britannica (Morgan als Geldgeber Edisons und als Gründer von General Electric).', after=60))
b.append(table(zeilen([
    ['Doku', '{video}'],
    ['Schriften', '{kaick} · {edison89} · {tesla19} · {devine} · {bairoch}'],
    ['Online', '{edpCW} · {pearl} · {edisonEB} · {steig} · {morgan} · {doe} · {topsy} · {lee}'],
]), [1600, 7652], head=['Art', 'Quellen (Nummern wie im Handout)'], first_center=False, sz=18))
b.append(para('', after=60))
b.append(para('Was du in welcher Quelle prüfst, wo die Stelle steht und was du danach änderst, steht in der '
              'Quellen-Checkliste («Quellen_Checkliste_Stromkrieg»). Den Artikel aus «Der Radiologe» habe ich im Volltext '
              'gelesen; die Online-Quellen habe ich über eine Websuche geprüft (9. Dezember 2026), ohne die Seiten selbst '
              'zu öffnen.', after=200))

b.append(heading('Deine zusätzlichen Links'))
b.append(table(zeilen([
    ['Wikipedia, «Stromkrieg»', 'Gut zum Einlesen. Nach dem FHNW-Leitfaden nicht zitierbar.'],
    ['ABB, «Tesla gegen Edison»', 'Fehlerhaft, wie du schreibst. Nicht mehr im Handout; höchstens mündlich als Beispiel '
     'für einen Mythos.'],
    ['Blog von naturenergie netze; Ørsted «energiewinde»', 'Firmenseiten ohne Belege. Zum Einlesen, nicht als Beleg.'],
    ['YouTube-Video «Tesla: Gegen den Strom»', 'Als Doku eingebunden {video}: Folie 6, 0:00–0:35. Noch eintragen: Kanal '
     'und Datum (stehen unter dem Video).'],
    ['BBC-Sendung', 'Konnte ich nicht öffnen. Möglich als zweite Doku, wenn du Titel, Sender und Datum lieferst; sonst '
     'weglassen.'],
    ['SRF Kultur, Romane über Edison', 'Im Handout nur noch als Hinweis «Romane», ohne Quellenangabe. Romane sind keine '
     'Quelle.'],
    ['National Geographic History', 'Nur noch Herkunft der drei Bilder (Bildnachweis), keine Quelle für Aussagen.'],
    ['van Kaick und Bachert, Der Radiologe', 'Fachzeitschrift, kurzer Überblick zu Tesla. Als geprüfte Quelle '
     'eingebaut {kaick}.'],
]), [3000, 6252], head=['Link', 'Einschätzung'], first_center=False, sz=18))
b.append(para('', after=160))

b.append(heading('Prüfprotokoll, vierte Runde (nach dem Kürzen der Quellen)'))
b.append(para('**1. Was schon gut ist**', after=40))
b.append(punkte([
    'Klare Leitfrage mit These; der Bezug zum Modul «Weltmacht USA» ist mit Zahlen belegt {bairoch,devine}.',
    'Beide Seiten kommen fair zu Wort: Edisons Sicherheitsargument {edison89} gegen das Kostenargument von Westinghouse '
    'und Tesla; Stärken und Schwächen beider Systeme stehen in einer Tabelle.',
    'Kontext USA und Europa (Gilded Age, Lauffen–Frankfurt, BBC in Baden) und Brücke in die Gegenwart (Steckdose, HGÜ, '
    'Einheit Tesla, Con Edison 2007).',
    'Das Kostenargument ist mit Zahlen belegt: Chicago 1893, Wechselstrom für 399’000 statt Gleichstrom für 554’000 '
    'Dollar {doe}.',
    'Wenige, gut erreichbare Quellen: Fast alle sind frei im Netz; dazu zwei Primärquellen von Edison und Tesla.',
], letters=False))
b.append(para('**2. Was noch fehlt**', after=40))
b.append(punkte([
    (f'Seitenzahlen fehlen bei {offene_seitenzahlen()[1]} Quellen, an {offene_seitenzahlen()[0]} Stellen.'
     if offene_seitenzahlen()[0] else 'Alle Seitenzahlen sind eingetragen.'),
    'Edison Papers {edpCW}: Fusion 1892, Versuche in Edisons Labor, Kemmler mit dem Westinghouse-Generator und '
    'Edisons gemischte Motive sind über die Suche bestätigt. Offen ist nur, ob Brown mit den öffentlichen '
    'Hundeversuchen von 1888 genannt wird.',
    'Primärquellen im Original: Edison {edison89} (S. 630 geprüft; offen ist die Stelle zu den Todesfällen) und Tesla '
    '{tesla19} (Teil IV, 50’000 Dollar).',
    'Beim Video {video} fehlen Kanal und Datum, beim US-Energieministerium {doe} Autorin oder Autor und Datum.',
], letters=False))
b.append(para('**3. Fazit**', after=40))
b.append(para('Inhaltlich und didaktisch vortragsreif. Abgabereif wird das Handout, wenn Kanal und Datum des Videos '
              'eingetragen und die wenigen offenen Stellen geprüft sind (Quellen-Checkliste).', after=200))
b.append(PB)

b.append(heading('Mögliche Fragen – und kurze Antworten'))
for _, q, a in FRAGEN:
    b.append(para(q, b=True, after=20, keep=True))
    b.append(para(T(a), after=110))
b.append(para('Weisst du etwas nicht: «Gute Frage, das habe ich nicht untersucht – ich schaue nach.» Das ist besser als raten.',
              after=0))
b.append(PB)

b.append(heading('Aussprache der englischen Namen und Begriffe'))
b.append(para('Grossbuchstaben markieren die betonte Silbe.', sz=18, after=60))
b.append(table([[a, b_] for a, b_ in AUSSPRACHE], [3600, 5652], head=['Name oder Begriff', 'So sprichst du es'],
               first_center=False, sz=18))
b.append(punkte(TIPPS_AUSSPRACHE))
b.append(PB)

b.append(para('Vorbereitung: Was lesen, was schauen?', b=True, sz=28, after=200))
b.append(heading('1. Lesen: nur deine Quellen (zusammen etwa 1½ Stunden)'))
b.append(table(zeilen([
    ['Edison Papers: «The Current Wars» {edpCW}', 'Wichtigste Quelle für Folien 4–9: Brown, elektrischer Stuhl, '
     'Morgan, General Electric. Online, ca. 20 Min.'],
    ['Edison Papers: «Myth Buster: Topsy the Elephant» {topsy}', 'Für die Mythen-Folie (11). Online, ca. 10 Min.'],
    ['US-Energieministerium: «The War of the Currents» {doe}', 'Kurz, englisch: Chicago 1893 mit Preisen, Niagara und '
     'Buffalo 1896, Gleichstrom heute. Ca. 5 Min.'],
    ['Britannica: Edison {edisonEB} und Morgan {morgan}', 'Nur die Stellen zu Edisons Geldgebern (1878) und zur Fusion '
     'zu General Electric. Ca. 5 Min.'],
    ['van Kaick und Bachert (2016), Der Radiologe {kaick}', 'Hast du als PDF. Vier Seiten auf Deutsch; S. 994 genau '
     'lesen (Patente, Chicago, Niagara). Ca. 15 Min.'],
    ['Edison (1889), North American Review {edison89}', 'S. 630 hast du. Lies noch den Anfang: Erwähnt er die '
     'Todesfälle in New York? Ca. 15 Min.'],
    ['Tesla: «My Inventions», Teil IV (1919) {tesla19}', 'Teslas eigene Erinnerung an seine Zeit bei Edison, mit der '
     'Stelle zu den 50’000 Dollar. Frei im Netz, englisch, ca. 15 Min.'],
    ['HLS: Charles E. L. Brown {steig}; ETHW: Pearl Street {pearl}; New York Times 2007 {lee}', 'Je eine kurze '
     'Seite. Zusammen ca. 10 Min.'],
    ['Devine (1983) {devine} und Bairoch (1982) {bairoch}', 'Nur die Zahlen auf Folie 3: bei Devine die Tabelle mit '
     '5 % und 78 %, bei Bairoch die Tabelle der Anteile an der Weltindustrie.'],
]), [3600, 5652], head=['Was', 'Wofür / wie lange'], first_center=False))
b.append(para('', after=160))
b.append(heading('2. Schauen'))
b.append(table(zeilen([
    ['YouTube: «Tesla: Gegen den Strom» {video}', 'Einmal ganz anschauen, nicht nur 0:00–0:35: Wie wird Tesla '
     'gezeigt? Wo kommt das Blitz-Foto? Kanal und Datum notieren.'],
    ['Deine BBC-Sendung', 'Nur wenn du sie als zweite Doku willst: Titel, Sender, Datum notieren.'],
    ['Spielfilme («The Current War», «Prestige» u. a.) und Romane', 'Unterhaltung, keine Quellen. Sie zeigen, wie die '
     'Mythen entstehen.'],
]), [3600, 5652], head=['Was', 'Wofür'], first_center=False))
b.append(para('', after=160))

b.append(heading('Zeitplan bis zum Vortrag'))
b.append(para('Den Übungsplan Tag für Tag bis zum 10. Dezember findest du im Übungsheft '
              '(«Uebungsheft_Stromkrieg»), zusammen mit Kernsätzen, Hintergrundwissen und Selbsttest.', after=0))

build(ROOT / 'vorbereitung' / 'Playbook_und_Vorbereitung_Stromkrieg.docx', b, 'Der Stromkrieg – Playbook und Vorbereitung')
