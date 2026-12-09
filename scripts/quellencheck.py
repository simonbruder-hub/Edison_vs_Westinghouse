"""Quellen-Checkliste: was du in welcher Quelle prüfst, wo es steht und was du danach änderst.

Aufruf: python3 scripts/quellencheck.py   → vorbereitung/Quellen_Checkliste_Stromkrieg.docx
Zeilennummern und Stand kommen aus latex/handout/main.tex: Steht dort schon \\cite[350]{devine} statt
\\citeoffen{devine}, erscheint die Stelle als erledigt. Fehlt eine Stelle in der Liste, bricht das Skript ab.
"""
import re

from fhnw_docx import ROOT, build, heading, items, para, rich, table
from quellen import BIB, HANDOUT, gemeinsame_zitate, offene_seitenzahlen

T = gemeinsame_zitate().text
ZIEL = ROOT / 'vorbereitung' / 'Quellen_Checkliste_Stromkrieg.docx'
ROH = HANDOUT.read_text(encoding='utf-8').splitlines()
ZEILEN = [re.sub(r'(?<!\\)%.*', '', z) for z in ROH]
ENTWURF_ZEILE = next(i + 1 for i, z in enumerate(ROH) if '\\entwurffalse' in z)
BIBTEXT = BIB.read_text(encoding='utf-8')
STELLEN, QUELLEN_OFFEN, ENTWURF = offene_seitenzahlen()


def nr(key):
    return T('{' + key + '}')


def bibfeld(key, feld):
    m = re.search(r'@\w+\{' + re.escape(key) + r',(.*?)\n\}', BIBTEXT, re.S)
    f = re.search(r'^\s*' + feld + r'\s*=\s*\{(.*)\},?\s*$', m.group(1), re.M) if m else None
    return f.group(1) if f else ''


def stelle(key, schnipsel):
    """(Zeile, Seite) des Verweises auf key bei diesem Text; Seite None = noch offen."""
    treffer = [i for i, z in enumerate(ZEILEN) if schnipsel in z]
    assert len(treffer) == 1, f'{schnipsel!r} steht {len(treffer)}-mal in main.tex'
    for i in (treffer[0], treffer[0] + 1):
        if f'\\citeoffen{{{key}}}' in ZEILEN[i]:
            return i + 1, None
        m = re.search(r'\\cite\[([^\]]*)\]\{' + re.escape(key) + r'\}', ZEILEN[i])
        if m:
            return i + 1, m.group(1).replace('--', '–')
    raise SystemExit(f'Kein Verweis auf {key} bei {schnipsel!r} in main.tex')


def zeilen_mit(key):
    return [i + 1 for i, z in enumerate(ZEILEN) if re.search(r'\\cite(offen)?(\[[^\]]*\])?\{' + key + r'\}', z)]


# ---------- Teil A: die fünf Schriften ----------
# (Schlüssel, Art, Zugang und Umrechnung, [(Text in main.tex, Aussage im Handout, Das muss dort stehen, Wo suchen)])
TEIL_A = [
    ('kaick', 'G. van Kaick und P. Bachert, «Wenn der Name zur Einheit wird: Nikola Tesla», Der Radiologe 56 (2016), '
     'S. 993–996',
     'Zugang: Hast du als PDF; PDF-Seite 1 = S. 993. Ich habe den Volltext gelesen. Lies trotzdem S. 994 kurz gegen, '
     'weil Folie 8 und Tab. 2 darauf bauen.', [
         ('Niagarafällen wird es gewählt', '1893: Teslas System für die Weltausstellung in Chicago und das Kraftwerk an '
          'den Niagarafällen', 'Chicago 1893 und Niagara mit dem Wechselstromsystem von Westinghouse und Tesla. Steht '
          'bei Niagara kein Jahr, schreib es mir', 'S. 994; Strg+F: Niagara, Chicago'),
     ]),
    ('edison89', 'T. A. Edison, «The dangers of electric lighting», North American Review 149 (Nov. 1889), S. 625–634',
     'Zugang: JSTOR über die FHNW; frei: inspectapedia.com/electric/Dangers_of_Electric_Lighting_Edison_1889.pdf. '
     'Umrechnen: Im JSTOR-PDF ist Seite 1 ein Deckblatt, Druckseite = PDF-Seite + 623.', [
         ('nichts rechtfertige Hochspannung', '1889 schrieb Edison, nichts rechtfertige Hochspannung und Wechselstrom',
          '«There is no plea which will justify the use of high-tension and alternating currents …»',
          'Strg+F: plea'),
         ('viel Kupfer', 'Tab. 1: Gleichstrom braucht viel Kupfer',
          '«They are employed solely to reduce investment in copper wire and real estate»', 'gleiche Stelle'),
         ('1889 starben in New York Menschen an Leitungen', 'Tab. 1: 1889 starben in New York Menschen an Leitungen',
          'Edison nennt die Todesfälle an Freileitungen in New York als Anlass. Findest du nichts, schreib es mir: '
          'Dann streiche ich den Verweis', 'Anfang des Aufsatzes; Strg+F: death, killed, wires'),
     ]),
    ('bairoch', 'P. Bairoch, «International industrialization levels from 1750 to 1980», Aufsatz, Journal of '
     'European Economic History 11 (1982), S. 269–333',
     'Zugang: nicht frei im Netz; swisscovery oder Dokumentlieferung. Die Werte stehen in der Tabelle der Anteile an '
     'der Weltindustrieproduktion (häufig zitiert als Tab. 10, S. 296; ohne Gewähr). Ohne Zugang bleibt der Verweis '
     'ohne Seite; so steht er jetzt im Handout.', [
         ('Industriemacht (Abb.', 'Zwischen 1880 und 1900 überholten die USA Grossbritannien',
          '1880: Grossbritannien 22,9 %, USA 14,7 %; 1900: Grossbritannien 18,5 %, USA 23,6 %',
          'Tabelle «relative shares»'),
         ('Eigene Darstellung, Zahlen aus', 'Abb. 3: alle Werte der Grafik',
          'USA 7,2 / 14,7 / 23,6 / 32,0; Grossbritannien 19,9 / 22,9 / 18,5 / 13,6; Deutschland 4,9 / 8,5 / 13,2 / '
          '14,8 (für 1860 / 1880 / 1900 / 1913)', 'gleiche Tabelle'),
     ]),
    ('devine', 'W. D. Devine, «From shafts to wires», Aufsatz, Journal of Economic History 43 (1983), S. 347–372',
     'Zugang: frei als PDF bei gwern.net/doc/economics/automation/1983-devine.pdf; die Druckseite steht oben. Deine '
     'S. 348 ist Tabelle 1 (Energie und Bruttosozialprodukt) mit dem Text zur Produktivität (1,3 % und 3,1 %): Das ist '
     'nicht unsere Stelle. Gesucht ist die Tabelle zu den Antriebsarten der Fabriken.', [
         ('Antriebsleistung der US-Industrie', 'Elektromotoren lieferten 1899 knapp 5 %, 1929 rund 78 % der '
          'Antriebsleistung der US-Industrie', 'Tabelle zur Antriebsleistung der US-Industrie in PS nach Art des '
          'Antriebs: Elektromotoren 1899 knapp 5 %, 1929 rund 78 %, eventuell als Summe aus zwei Zeilen',
          'Strg+F: 1899, electric motors; nach S. 348'),
     ]),
    ('tesla19', 'N. Tesla, «My Inventions», Teil IV, Electrical Experimenter, Mai 1919',
     'Du hast Teil I gefunden («My Early Life», Februar 1919). Die Stelle steht in Teil IV: «The Discovery of the Tesla '
     'Coil and Transformer», Heft Mai 1919. Scan: worldradiohistory.com, Archiv «Electrical Experimenter»; Text ohne '
     'Seitenzahlen: en.wikisource.org/wiki/My_Inventions. Nur diese eine Aussage prüfen.', [
         ('In Teslas eigenem Bericht von 1919', 'In Teslas Bericht von 1919 machte «der Manager» das Versprechen, '
          'nicht Edison', '«The Manager had promised me fifty thousand dollars on the completion of this task but it '
          'turned out to be a practical joke.» Seite im Heft notieren', 'Teil IV; Strg+F: fifty thousand'),
     ]),
]

# ---------- Teil B: Online-Quellen und Video (Inhalt prüfen) ----------
TEIL_B = [
    ('edpCW', 'Diese Aussagen stützen sich nur auf diesen Essay; jede muss dort stehen: (1) «current wars» in den '
     'späten 1880er- und frühen 1890er-Jahren; (2) Harold P. Brown tötete 1888 öffentlich Hunde, mit Hilfe aus Edisons '
     'Labor; (3) Brown setzte sich für den elektrischen Stuhl ein, 1890 die erste Hinrichtung; (4) J. P. Morgan '
     'finanzierte Edison; (5) 1892 Fusion von Edison General Electric und Thomson-Houston zu General Electric, mit '
     'Morgan, Edisons Name fällt weg; (6) danach setzte auch GE auf Wechselstrom.',
     'Fehlt ein Punkt, schreib mir die Nummer. Dann streiche ich die Aussage oder formuliere sie vorsichtiger.'),
    ('pearl', 'Pearl Street eröffnet am 4. September 1882; rund 85 Kunden und 400 Lampen; kleines Versorgungsgebiet '
     '(etwa eine Viertelquadratmeile, also ein Quartier).', ''),
    ('steig', 'Charles E. L. Brown: Übertragung Lauffen–Frankfurt 1891 mit der Maschinenfabrik Oerlikon (Drehstrom, '
     '175 km), zusammen mit der AEG; Gründung der BBC 1891 in Baden mit Walter Boveri.',
     'Fehlen die 175 km oder die AEG, schreib es mir; dann kürze ich die Stelle.'),
    ('topsy', 'Topsy starb 1903 (Luna Park, Coney Island); Edison war nicht beteiligt; seine Filmfirma filmte.', ''),
    ('lee', 'Con Edison schaltet am 14. November 2007 den letzten Gleichstromanschluss in Manhattan ab.',
     'Die Autorin heisst Jennifer 8. Lee; die «8» gehört zum Namen.'),
    ('video', 'Titel «Tesla: Gegen den Strom»; der Ausschnitt 0:00–0:35 läuft auf Folie 6.',
     'Kanal und Datum notieren (stehen unter dem Video), dazu die Minute mit dem Blitz-Foto (Teil C).'),
]

# Prüfen, dass jede rote Stelle in Teil A vorkommt
offen = sorted((i + 1, m.group(1)) for i, z in enumerate(ZEILEN) for m in re.finditer(r'\\citeoffen\{([^}]*)\}', z))
erfasst = sorted((zeile, key) for key, _, _, stellen in TEIL_A for schnipsel, *_ in stellen
                 for zeile, seite in [stelle(key, schnipsel)] if seite is None)
assert offen == erfasst, f'Checkliste und main.tex passen nicht zusammen: {sorted(set(offen) ^ set(erfasst))}'

b = []
b.append(para('Der Stromkrieg – Quellen-Checkliste', b=True, sz=36, jc='center', after=60))
if ENTWURF and STELLEN:
    stand = f'Stand: {STELLEN} rote «S. ?» bei {QUELLEN_OFFEN} Quellen'
elif STELLEN:
    stand = f'Stand: Endfassung, {STELLEN} Verweise ohne Seitenzahl'
else:
    stand = 'Stand: alle Seitenzahlen eingetragen'
b.append(para(f'Was du in welcher Quelle prüfst, wo es steht und was du danach änderst · {stand}', jc='center',
              after=200))
b.append(para('Mit dieser Liste prüfst du die Quellen. Die Nummern [n] gelten auch für Folien und Karteikarten. Es sind '
              'nur noch 11 Quellen: 1 Doku, 5 Schriften und 5 Online-Quellen. Zeitbedarf: etwa 1½ Stunden am Computer; '
              'alle Quellen ausser Bairoch sind frei im Netz oder als PDF bei dir.', after=120))

b.append(heading('Überblick: offene Punkte und mögliche Fehler'))
b.append(para('Hier steht alles, was noch fehlt oder falsch sein könnte. Die Einzelheiten folgen in den Teilen A bis D.',
              after=60))
fehler = []
if ENTWURF and STELLEN:
    fehler.append(f'**Handout: {STELLEN} rote «S. ?» bei {QUELLEN_OFFEN} Quellen.** Nie so drucken: Seitenzahlen '
                  'nachtragen (Teil A) oder spätestens am 8. Dezember auf Endfassung umstellen (Teil D).')
fehler += [
    '**Quellen gekürzt:** Handout und Folien haben nur noch 11 Quellen. Gestrichen sind Jonnes, Hughes, Carlson, '
    'Essig, Cole und Chandler, David, die New York Times 1931, die Met, National Geographic (nur noch im Bildnachweis), '
    'die Encyclopedia of Cleveland History, IEC, ABB, Gotland, Bundesnetzagentur, SAE und SRF. Aussagen, die nur dort '
    'standen, sind entfernt: Lizenzverzicht 1891, Niagara–Buffalo 1896, Patentabkommen 1896, Gaulard und Gibbs, '
    'Ferraris, Brush und GE, Teslas Kritik von 1931, SuedLink, HGÜ 1954, Ladestecker-Norm, Generator-Beschaffung.',
    '**Edison Papers {edpCW}:** trägt jetzt sechs Aussagen (Teil B). Das ist die wichtigste Prüfung.',
    '**Edison 1889 {edison89}:** S. 630 bestätigt. Offen: Nennt er die Todesfälle in New York? (Teil A)',
    '**Tesla 1919 {tesla19}:** Teil IV statt Teil I öffnen, Satz mit «fifty thousand dollars» suchen (Teil A).',
    '**Devine {devine}:** S. 348 ist die falsche Tabelle; gesucht ist die mit 1899 und 1929 (Teil A).',
    '**Van Kaick {kaick}, S. 994:** Niagara und Chicago 1893 gegenlesen (Teil A).',
    '**HLS {steig}:** Stehen 175 km, AEG und BBC 1891 im Artikel? (Teil B)',
    '**Video {video}:** Kanal und Datum fehlen im Verzeichnis (Teil B).',
    '**Zweite Doku (freiwillig):** Die BBC-Sendung nehme ich nur auf, wenn du Titel, Sender und Datum lieferst.',
    '**Technik:** Morph, Animationen und Onlinevideo konnte ich nicht in echtem PowerPoint testen. Klick die '
    'Präsentation einmal am Präsentationsrechner durch, Folie 6 mit Ton.',
    '**Lange Ausarbeitung:** nicht gekürzt, sie hat noch ihre eigenen Quellen; nur zum Nachlesen für dich.',
]
b.append(items([T(f) for f in fehler], letters=False))
b.append(para('', after=100))

b.append(heading('So gehst du vor'))
b.append(items([
    '**Teil A (Schriften):** Quelle öffnen, die Stelle mit dem Suchwort finden, prüfen, ob die Aussage so dasteht, und '
    'die Seite in die Spalte «Seite» schreiben. Das Handout ist auf Endfassung gestellt: Ein Verweis ohne Seite steht '
    'einfach ohne Seitenzahl da, nichts ist rot.',
    '**Teil B (Online und Video):** Link öffnen und prüfen, ob die Aussage dasteht. Als Zugriffsdatum steht der 9. '
    'Dezember 2026; öffnest du eine Seite an einem anderen Tag, schreib mir das Datum.',
    '**Mir schicken oder selbst eintragen:** Am einfachsten schickst du mir die Werte, z. B. «Zeile 136: S. 350». Ich '
    'trage alles ein und erzeuge Handout, Overleaf-ZIP und diese Liste neu. Selbst eintragen: Teil D.',
    '**Steht etwas anders da,** änderst du nichts selbst, sondern schreibst mir die Stelle. Dann passe ich Handout, '
    'Folien und Karten zusammen an.',
], letters=True))
b.append(para('**Gedruckte Seite, nicht PDF-Seite:** Ins Handout gehört die Seitenzahl, die auf der Seite gedruckt '
              'ist. Der PDF-Betrachter zählt anders; wie du umrechnest, steht bei jedem Aufsatz.', after=160))

b.append(heading(f'Teil A: die fünf Schriften ({STELLEN} Stellen ohne Seitenzahl)'))
for key, titel, zugang, stellen in sorted(TEIL_A, key=lambda q: int(nr(q[0]).strip('[]'))):
    zeilen = []
    for schnipsel, aussage, muss, wo in stellen:
        zeile, seite = stelle(key, schnipsel)
        zeilen.append([str(zeile), aussage, muss, wo, f'S. {seite} ✓' if seite else ''])
    b.append(para(f'**{nr(key)} {titel}**', after=20, keep=True))
    b.append(para(zugang, sz=18, after=60, keep=True))
    b.append(table(zeilen, [700, 2650, 3300, 1850, 752],
                   head=['Zeile', 'Aussage im Handout', 'Das muss in der Quelle stehen', 'Wo suchen', 'Seite'],
                   sz=17, keep=len(zeilen) <= 4))
    b.append(para('', after=60))

b.append(heading('Teil B: Online-Quellen und Video öffnen, Aussage prüfen'))
b.append(para('Die Links sind auch in meiner Nachricht im Chat, dort zum Anklicken. «Zeile» meint main.tex.', sz=18,
              after=80))
for key, muss, extra in sorted(TEIL_B, key=lambda q: int(nr(q[0]).strip('[]'))):
    titel = bibfeld(key, 'title').replace('\\&', '&').replace('{', '').replace('}', '')
    zeilen = ', '.join(str(z) for z in zeilen_mit(key))
    b.append(para(f'**{nr(key)} {titel}** (Zeile {zeilen})', after=20, keep=True))
    text = f'Link: {bibfeld(key, "url")}\nDas muss dort stehen: {muss}'
    if extra:
        text += f'\nZusätzlich: {extra}'
    text += '\nGeöffnet am: ____________'
    b.append(para(text, sz=18, after=50, lines=True))

b.append(para('', after=100))

b.append(heading('Teil C: Freiwillig – das Blitz-Foto von 1899'))
b.append(para('Gemeint ist das berühmte Foto, auf dem Tesla 1899 in seinem Labor in Colorado Springs ruhig auf einem '
              'Stuhl sitzt und liest, während meterlange künstliche Blitze aus seinem Hochspannungssender durch den Raum '
              'schlagen. Aufgenommen hat es der Fotograf Dickenson V. Alley, gedruckt wurde es 1900 in «Century '
              'Magazine». Es ist eine Doppelbelichtung: Blitze und Tesla wurden getrennt aufgenommen und auf derselben '
              'Platte übereinander belichtet. Der Hinweis stammt aus der Video-Analyse, die du mir geschickt '
              'hast. Er steht nur als freiwilliger Satz auf Karte 11, nicht im Handout und nicht auf den Folien.',
              after=60))
b.append(items([
    f'**Prüfen:** im Video {nr("video")} die Stelle suchen, an der das Foto als Doppelbelichtung erklärt wird, und die '
    'Minute notieren. Ansehen kannst du das Foto bei der Public Domain Review («Nikola Tesla in his Laboratory»).',
    '**Kommt es im Video vor:** Satz sagen, wenn auf Folie 11 Zeit bleibt. **Sonst:** weglassen.',
], letters=False))
b.append(para('', after=100))

b.append(heading('Teil D: Selbst eintragen in Overleaf'))
b.append(items([
    'Seitenzahl: In main.tex in der angegebenen Zeile \\citeoffen{devine} durch \\cite[Seite]{devine} ersetzen, '
    'z. B. \\cite[350]{devine}; mehrere Seiten: \\cite[350--351]{devine}. Die Zeilennummern zeigt Overleaf links an.',
    'Kanal und Datum des Videos: in quellen.bib beim Eintrag video die Zeilen author = {{Name des Kanals}} und date = '
    '{JJJJ-MM-TT} ergänzen.',
    'Anderes Zugriffsdatum: in quellen.bib beim Eintrag urldate = {2026-12-09} anpassen.',
    f'Zum Prüfen kannst du die offenen Stellen rot einblenden: in main.tex Zeile {ENTWURF_ZEILE} ein Prozentzeichen vor '
    '\\entwurffalse setzen. Vor dem Drucken wieder löschen.',
    'Neu kompilieren («Recompile») und das PDF herunterladen. Schick mir danach main.tex und quellen.bib, damit Folien, '
    'Karten und Playbook dieselben Angaben bekommen.',
], letters=True))

build(ZIEL, b, 'Der Stromkrieg – Quellen-Checkliste')
