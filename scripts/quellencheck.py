"""Quellen-Checkliste: was du in welcher Quelle prüfst, wo es steht und was du danach änderst.

Aufruf: python3 scripts/quellencheck.py   → vorbereitung/Quellen_Checkliste_Stromkrieg.docx
Zeilennummern und Stand kommen aus latex/handout/main.tex: Steht dort schon \\cite[57]{jonnes} statt
\\citeoffen{jonnes}, erscheint die Stelle als erledigt. Fehlt eine Stelle in der Liste, bricht das Skript ab.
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


# ---------- Teil A: Quellen mit fehlenden Seitenzahlen ----------
# (Schlüssel, Art, Zugang und Umrechnung, [(Text in main.tex, Aussage im Handout, Das muss dort stehen, Wo suchen)])
TEIL_A = [
    ('jonnes', 'J. Jonnes, «Empires of Light», Buch, Random House 2003',
     'Zugang: swisscovery (fhnw.swisscovery.slsp.ch), sonst Fernleihe (dauert einige Tage). Stelle finden: Register '
     '(Index) hinten im Buch. Hast du eine andere Ausgabe (z. B. Taschenbuch 2004), schreib mir das Jahr dazu.', [
         ('von den Niagarafällen nach Buffalo', 'Kostenargument: billiger Strom über weite Strecken, z. B. Niagara → '
          'Buffalo', 'Wechselstrom brachte Strom billig über weite Strecken; Beispiel Niagara–Buffalo',
          'Register: Niagara Falls, Buffalo'),
         ('Geldgeber & Bankier', 'Geldgeber Edisons: Bankier J. P. Morgan',
          'Morgan (Drexel, Morgan & Co.) finanzierte Edisons Elektrofirma', 'Register: Morgan, J. P.'),
         ('Edisons Name verschwindet', '1892: Fusion zu General Electric, eingefädelt von Banken um Morgan; Edisons '
          'Name verschwindet', 'Edison General Electric und Thomson-Houston werden 1892 General Electric; Morgan '
          'steht dahinter; «Edison» fällt aus dem Namen', 'Register: General Electric, Thomson-Houston'),
         ('fliesst rund 40', '1896: Strom von den Niagarafällen rund 40 km nach Buffalo',
          'November 1896, Niagara–Buffalo, rund 26 Meilen (≈ 42 km)', 'Register: Buffalo, Niagara Falls'),
         ('Gleichstrom brauchte viele kleine', 'Gleichstrom brauchte viele kleine Kraftwerke, Wechselstrom wenige '
          'grosse', 'Gleichstrom reichte nur etwa eine Meile weit, darum ein Kraftwerk pro Quartier',
          'Register: direct current, central station'),
         ('und auch GE setzte auf Wechselstrom', '1892 ging Edisons Firma in GE auf; auch GE setzte auf Wechselstrom',
          'GE übernahm mit Thomson-Houston das Wechselstromgeschäft', 'Register: General Electric'),
         ('Konkurrenten stritten vor Gericht um Patente', 'Gilded Age: Bankiers finanzierten die Firmen; die '
          'Konkurrenten stritten vor Gericht um Patente', 'Patentprozesse zwischen Edisons Firma und Westinghouse',
          'Register: patents, litigation'),
         ('Westinghouse kaufte die US-Rechte', 'Transformator von Gaulard und Gibbs; Westinghouse kaufte die US-Rechte',
          'Westinghouse erwarb Mitte der 1880er-Jahre die US-Rechte am Transformator von Gaulard und Gibbs',
          'Register: Gaulard, Gibbs'),
         ('teilten ab 1896 ihre Patente', 'Ab 1896 teilten GE und Westinghouse ihre Patente',
          'Patentabkommen zwischen General Electric und Westinghouse, 1896', 'Register: patent agreement, General '
          'Electric'),
         ('Den Transformator gab es schon in Europa', 'Mythen-Tabelle: Den Transformator gab es schon in Europa',
          'wie die Stelle zu Gaulard und Gibbs (gleiche Seite)', 'Register: Gaulard, Gibbs'),
         ('und Thomson-Houston entstanden, eingefädelt', 'Glossar «General Electric»: 1892 entstanden, eingefädelt '
          'von Banken um Morgan', 'wie die Stelle zur Fusion 1892 (gleiche Seite)', 'Register: General Electric'),
     ]),
    ('hughes58', 'T. P. Hughes, «Harold P. Brown and the executioner’s current», Aufsatz, Business History Review '
     '32 (1958), S. 143–165',
     'Zugang: Cambridge Core über das FHNW-Netz (doi.org/10.1017/S0007680500011004) oder JSTOR. Umrechnen: im '
     'Cambridge-PDF ist PDF-Seite 1 = S. 143 (Druckseite = PDF-Seite + 142), bei JSTOR + 141 wegen des Deckblatts. '
     'Stelle finden: Suchfunktion (Strg+F).', [
         ('den elektrischen Stuhl einzuführen', 'Brown tötete öffentlich Tiere und half, den elektrischen Stuhl '
          'einzuführen', 'Browns Vorführungen 1888/89 und sein Einsatz für die Hinrichtung mit Wechselstrom im Staat '
          'New York', 'Strg+F: dog, execution'),
         ('tötet öffentlich Hunde', '1888: Brown tötet öffentlich Hunde',
          'Vorführung mit Hunden im Juli 1888 am Columbia College in New York', 'Strg+F: Columbia, dog'),
         ('gegen dessen Willen beschafft', 'Den Generator von Westinghouse hatte Brown gegen dessen Willen beschafft',
          'Brown beschaffte Westinghouse-Generatoren über Umwege (Thomson-Houston), ohne Zustimmung von Westinghouse',
          'Strg+F: Thomson-Houston, dynamo'),
         ('mit Hilfe aus Edisons Labor', 'Mythen-Tabelle: Tierversuche von Brown mit Hilfe aus Edisons Labor',
          'Versuche in Edisons Labor in West Orange, mit Edisons Mitarbeiter Arthur Kennelly',
          'Strg+F: West Orange, Kennelly'),
     ]),
    ('carlson', 'W. B. Carlson, «Tesla: Inventor of the Electrical Age», Buch, Princeton University Press 2013',
     'Zugang: swisscovery, auch als E-Book möglich. Stelle finden: Register (Index).', [
         ('Tesla verzichtet auf seine Lizenzgebühren', '1891: Westinghouse in Finanznot; Tesla verzichtet auf seine '
          'Lizenzgebühren', 'Tesla gibt 1891 seinen Anspruch auf Lizenzgebühren pro PS auf, weil Westinghouse in '
          'Geldnot ist. Nennt Carlson ein anderes Jahr oder eine Gegenleistung, schreib es mir',
          'Register: royalties, Westinghouse'),
         ('Das Drehfeld fand Galileo Ferraris', 'Das Drehfeld fand Ferraris in Turin zur selben Zeit wie Tesla',
          'Ferraris entdeckte das Drehfeld Mitte der 1880er-Jahre unabhängig von Tesla', 'Register: Ferraris'),
         ('das Drehfeld fand Ferraris gleichzeitig', 'Mythen-Tabelle: das Drehfeld fand Ferraris gleichzeitig',
          'wie oben (gleiche Seite)', 'Register: Ferraris'),
     ]),
    ('essig', 'M. Essig, «Edison and the Electric Chair», Buch, Walker & Company 2003',
     'Zugang: swisscovery, sonst Fernleihe. Stelle finden: Register (Index).', [
         ('starb in Manhattan ein Arbeiter', '1889 starb in Manhattan ein Arbeiter in den Leitungen',
          'John Feeks, Leitungsarbeiter der Western Union, starb im Oktober 1889 in den Drähten über der Strasse',
          'Register: Feeks (laut früherer Recherche Kapitel 17)'),
         ('1890 & Erste Hinrichtung', '1890: erste Hinrichtung auf dem elektrischen Stuhl',
          'William Kemmler, 6. August 1890, Gefängnis Auburn (Staat New York)', 'Register: Kemmler, Auburn'),
     ]),
    ('bairoch', 'P. Bairoch, «International industrialization levels from 1750 to 1980», Aufsatz, Journal of '
     'European Economic History 11 (1982), S. 269–333',
     'Zugang: swisscovery; die Zeitschrift ist nicht auf JSTOR, sonst Kopie per Dokumentlieferung. Die Werte stehen in '
     'der Tabelle der Anteile an der Weltindustrieproduktion (häufig zitiert als Tab. 10, S. 296; ohne Gewähr). '
     'Bekommst du Bairoch nicht: Dieselben Werte druckt Paul Kennedy, «The Rise and Fall of the Great Powers» (1987), '
     'mit Bairoch als Quelle; sag mir dann Bescheid.', [
         ('Industriemacht (Abb.', 'Zwischen 1880 und 1900 überholten die USA Grossbritannien',
          '1880: Grossbritannien 22,9 %, USA 14,7 %; 1900: Grossbritannien 18,5 %, USA 23,6 %',
          'Tabelle «relative shares» (Tab. 10?)'),
         ('Eigene Darstellung, Zahlen aus', 'Abb. 3: alle Werte der Grafik',
          'USA 7,2 / 14,7 / 23,6 / 32,0; Grossbritannien 19,9 / 22,9 / 18,5 / 13,6; Deutschland 4,9 / 8,5 / 13,2 / '
          '14,8 (für 1860 / 1880 / 1900 / 1913)', 'gleiche Tabelle'),
     ]),
    ('nyt31', '«Tesla says Edison was an empiricist», The New York Times, 19. Oktober 1931 (Tag nach Edisons Tod)',
     'Zugang: TimesMachine der New York Times (Abo) oder ProQuest Historical Newspapers über die Bibliothek; Abschrift '
     'bei teslauniverse.com (Artikel «Tesla says Edison was an empiricist»), dort steht oft auch die Seite. Bei einer '
     'Zeitung kommt die Seite ins Literaturverzeichnis (in quellen.bib: pages = {…}); im Text wird \\citeoffen{nyt31} '
     'zu \\cite{nyt31}.', [
         ('viel Probieren, wenig Theorie', '1931 kritisierte Tesla Edisons Methode: viel Probieren, wenig Theorie',
          '«If Edison had a needle to find in a haystack he would proceed at once with the diligence of the bee to '
          'examine straw after straw …» und «… a little theory and calculation would have saved him ninety per cent '
          'of his labor.»', 'Zeitungsseite notieren'),
     ]),
    ('edison89', 'T. A. Edison, «The dangers of electric lighting», North American Review 149 (Nov. 1889), S. 625–634',
     'Zugang: JSTOR über die FHNW (Titel suchen); frei: inspectapedia.com/electric/Dangers_of_Electric_Lighting_Edison_'
     '1889.pdf (Kopie des JSTOR-PDF) und eine Abschrift bei teslauniverse.com. Umrechnen: Im JSTOR-PDF ist Seite 1 ein '
     'Deckblatt, Druckseite = PDF-Seite + 623.', [
         ('nichts rechtfertige Hochspannung', '1889 schrieb Edison, nichts rechtfertige Hochspannung und Wechselstrom',
          '«There is no plea which will justify the use of high-tension and alternating currents …»',
          'Strg+F: plea'),
     ]),
    ('devine', 'W. D. Devine, «From shafts to wires», Aufsatz, Journal of Economic History 43 (1983), S. 347–372',
     'Zugang: frei als PDF bei gwern.net/doc/economics/automation/1983-devine.pdf; sonst Cambridge Core oder JSTOR. Die '
     'Druckseite steht auf jeder Seite oben.', [
         ('Antriebsleistung der US-Industrie', 'Elektromotoren lieferten 1899 knapp 5 %, 1929 rund 78 % der '
          'Antriebsleistung der US-Industrie', 'Tabelle zu den Antriebsquellen der US-Industrie (mechanical drive, in '
          'PS): Elektromotoren 1899 knapp 5 %, 1929 rund 78 %, eventuell als Summe aus zwei Zeilen',
          'Strg+F: 1899, electric motors'),
     ]),
    ('david92', 'P. A. David, «Heroes, herds and hysteresis …», Aufsatz, Industrial and Corporate Change 1 (1992), '
     'S. 129–180',
     'Zugang: Oxford Academic über die FHNW (doi.org/10.1093/icc/1.1.129). Umrechnen: PDF-Seite 1 = S. 129.', [
         ('(Pfadabhängigkeit)', 'Standards aus der Pionierzeit bleiben lange bestehen (Pfadabhängigkeit)',
          'Frühe Entscheidungen für ein technisches System wirken lange nach (path dependence, lock-in), am Beispiel '
          'des «battle of the systems»', 'Strg+F: path dependen, lock-in; meist in der Einleitung'),
     ]),
    ('cole', 'B. M. Cole und D. Chandler, «A model of competitive impression management …», Aufsatz, Administrative '
     'Science Quarterly 64 (2019)',
     'Zugang: Du hast das PDF; sonst SAGE über die FHNW (doi.org/10.1177/0001839218821439). Umrechnen: PDF-Seite 1 = '
     'S. 1020. Kontrolliere auch die letzte Seite: Im Verzeichnis steht 1063.', [
         ('mit besserer Technik gegenstandslos', 'Westinghouse ignorierte die Kampagne zuerst, bestritt dann die '
          'Vorwürfe und machte sie mit besserer Technik gegenstandslos', 'Die Abfolge der Antworten von Westinghouse '
          'auf Edisons Angriffe: erst schweigen, dann bestreiten, dann mit Technik und Belegen entkräften',
          'Zusammenfassung lesen; Strg+F: silence, deny, refut'),
     ]),
    ('tesla19', 'N. Tesla, «My Inventions», Teil IV, Electrical Experimenter, Mai 1919',
     'Zugang: Scan des Hefts bei worldradiohistory.com (Archiv «Electrical Experimenter», Heft Mai 1919, vermutlich '
     'worldradiohistory.com/Archive-Electrical-Experimenter/EE-1919-05.pdf); Text ohne Seitenzahlen bei '
     'en.wikisource.org/wiki/My_Inventions. Zusätzlich in quellen.bib Band, Nummer und Seiten von Teil IV eintragen '
     '(stehen im Heft).', [
         ('In Teslas eigenem Bericht von 1919', 'In Teslas Bericht von 1919 machte «der Manager» das Versprechen, '
          'nicht Edison', '«The Manager had promised me fifty thousand dollars on the completion of this task but it '
          'turned out to be a practical joke.» Prüfe auch, dass die Stelle in Teil IV (Mai 1919) steht',
          'Strg+F: fifty thousand, practical joke'),
     ]),
]

# ---------- Teil B: Online-Quellen (Inhalt prüfen, Datum eintragen) ----------
TEIL_B = [
    ('edpCW', 'Die «current wars» in den späten 1880er- und frühen 1890er-Jahren: Edisons Gleichstrom gegen das '
     'Wechselstromsystem von Westinghouse.', ''),
    ('pearl', 'Pearl Street eröffnet am 4. September 1882; rund 85 Kunden und 400 Lampen; kleines Versorgungsgebiet '
     '(etwa eine Viertelquadratmeile).', 'Steht dort nichts zu Leitungsverlusten oder Kupfer, sag es mir: Dann '
     'streiche ich in Tab. 1 «viel Kupfer» oder belege es mit Jonnes.'),
    ('met', 'Titel «The Electric Light», Currier & Ives, Jahr 1880, Inv.-Nr. 52.632.204; die Beschreibung nennt '
     'Edison und Brush.', 'Steht ein anderes Jahr, passe ich Bildlegende und Folie 11 an.'),
    ('natgeo', 'Artikel «Edison and Tesla» (History Magazine, Juli/August 2016); Bildnachweise: De Agostini/Getty '
     'Images (Stich 1889), MPI/Getty Images (Karikatur 1880), Granger/Cordon Press (Hinrichtung 1890).',
     'Autorin oder Autor und genaues Datum notieren; im Verzeichnis steht noch «National Geographic».'),
    ('ech', 'Brush Electric: 1889 von Thomson-Houston gekauft, 1892 Teil von General Electric.',
     'Nennt der Artikel für General Electric 1891, bleibt 1892 (Gründung von GE); sag es mir trotzdem.'),
    ('steig', 'Charles E. L. Brown: Übertragung Lauffen–Frankfurt 1891 mit der Maschinenfabrik Oerlikon (175 km); '
     'Gründung der BBC 1891 in Baden.', 'Fehlen die 175 km, schreib es mir; dann belege ich die Länge anders.'),
    ('iec', 'Schweiz 230 V / 50 Hz, USA 120 V / 60 Hz; genauer Seitentitel.', ''),
    ('abb', 'Wörtlich: «grausame Experimente mit Hunden, Pferden und sogar einem Elefanten», mit Edison als '
     'Handelndem; Datum 31.10.2023.', 'Steht der Satz anders, passe ich das Zitat im Handout wörtlich an.'),
    ('topsy', 'Topsy starb 1903 (Luna Park, Coney Island); Edison war nicht beteiligt; seine Filmfirma filmte.', ''),
    ('gotland', '1954: erste kommerzielle HGÜ-Verbindung (Gotland–Festland), gebaut von ASEA.', ''),
    ('bnetza', 'SuedLink vollständig genehmigt (Meldung vom 10.10.2025); rund 700 km; Windstrom von Nord nach Süd; '
     'Inbetriebnahme Ende 2028.', ''),
    ('nacs', 'Teslas Ladestecker (NACS) wird als SAE J3400 genormt; Datum der Meldung.', ''),
    ('lee', 'Con Edison schaltet am 14. November 2007 den letzten Gleichstromanschluss in Manhattan ab.',
     'Die Autorin heisst Jennifer 8. Lee; die «8» gehört zum Namen.'),
    ('srf', 'Beide Romane: «Licht» von Anthony McCarten und «Die letzten Tage der Nacht» von Graham Moore.',
     'Autorin oder Autor und Datum des Beitrags notieren; im Verzeichnis steht noch «SRF Kultur».'),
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
b.append(para('Mit dieser Liste machst du das Handout fertig. Die Nummern [n] gelten auch für Folien und Karteikarten. '
              'Zeitbedarf: Aufsätze und Online-Quellen gut 2 Stunden am Computer; die drei Bücher etwa 1 Stunde in der '
              'Bibliothek.', after=120))

b.append(heading('Überblick: offene Punkte und mögliche Fehler'))
b.append(para('Hier steht alles, was noch fehlt oder falsch sein könnte. Die Einzelheiten folgen in den Teilen A bis D.',
              after=60))
fehler = []
if ENTWURF and STELLEN:
    fehler.append(f'**Handout: {STELLEN} rote «S. ?» bei {QUELLEN_OFFEN} Quellen.** Nie so drucken: Seitenzahlen '
                  'nachtragen (Teil A) oder spätestens am 8. Dezember auf Endfassung umstellen (Teil D).')
fehler += [
    '**Zugriffsdaten:** Die Daten der 14 Online-Quellen sind Platzhalter; ersetze sie durch dein Datum (Teil B).',
    '**Autor und Datum fehlen** bei National Geographic {natgeo} und SRF Kultur {srf} (Teil B).',
    '**Pearl Street {pearl}:** Steht auf der Seite etwas zu Leitungsverlusten oder Kupfer? Sonst «viel Kupfer» in '
    'Tab. 1 streichen oder mit Jonnes belegen.',
    '**Lizenzverzicht 1891 {carlson}:** Jahr und mögliche Gegenleistung bei Carlson prüfen; betrifft Folie 8, Handout '
    'und Karte 8.',
    '**Brush Electric {ech}:** Nennt die Enzyklopädie für General Electric 1891, bleibt 1892 richtig.',
    '**Karikatur {met}:** Jahr 1880 im Katalog der Met bestätigen; sonst ändern sich Bildlegende und Folie 11.',
    '**Tesla 1919 {tesla19}:** Steht die Stelle in Teil IV (Mai 1919)? Band, Nummer und Seiten fehlen noch im '
    'Verzeichnis.',
    '**Cole und Chandler {cole}:** Endet der Aufsatz auf S. 1061 oder 1063?',
    '**ABB {abb}:** Steht das Zitat wörtlich so da?',
    '**HLS {steig}:** Nennt der Artikel die 175 km?',
    '**Zitate im Original:** Edison 1889 {edison89} («no plea …») und New York Times 1931 {nyt31} (Nadel im '
    'Heuhaufen).',
    '**Blitz-Foto:** nur sagen, wenn es bei Carlson {carlson} steht (Teil C).',
    '**Technik:** Morph, Animationen und Onlinevideo konnte ich nicht in echtem PowerPoint testen. Klick beide '
    'Fassungen (mit und ohne Video) einmal am Präsentationsrechner durch.',
    '**Lange Ausarbeitung:** Gelb markierte Platzhalter im Literaturverzeichnis; nur wichtig, wenn du sie abgibst.',
]
b.append(items([T(f) for f in fehler], letters=False))
b.append(para('', after=100))

b.append(heading('So gehst du vor'))
b.append(items([
    '**Teil A (das Wichtigste):** Jede Zeile ist ein rotes «S. ?» im Handout. Quelle öffnen, die Stelle mit dem '
    'Suchwort finden, prüfen, ob die Aussage so dasteht, und die Seite in die Spalte «Seite» schreiben.',
    '**Teil B:** Link öffnen, prüfen, ob die Aussage dasteht, und das Datum notieren, an dem du die Seite geöffnet hast. '
    'Die Daten im Literaturverzeichnis sind Platzhalter.',
    '**Mir schicken oder selbst eintragen:** Am einfachsten schickst du mir die Werte, z. B. «Zeile 73: S. 57» und '
    '«Online-Quellen am 5.12. geöffnet». Ich trage alles ein und erzeuge Handout, Overleaf-ZIP und diese Liste neu. '
    'Selbst eintragen: Teil D.',
    '**Steht etwas anders da,** änderst du nichts selbst, sondern schreibst mir die Stelle. Dann passe ich Handout, '
    'Folien und Karten zusammen an.',
    '**Spätestens am 8. Dezember** stellen wir auf Endfassung um, auch wenn nicht alles gefunden ist: Fehlende '
    'Seitenzahlen fallen dann weg, die roten Marken verschwinden.',
], letters=True))
b.append(para('**Gedruckte Seite, nicht PDF-Seite:** Ins Handout gehört die Seitenzahl, die auf der Seite gedruckt '
              'ist. Der PDF-Betrachter zählt anders; wie du umrechnest, steht bei jedem Aufsatz.', after=160))

b.append(heading(f'Teil A: Seitenzahlen nachtragen ({STELLEN} offene Stellen)'))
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

b.append(heading('Teil B: Online-Quellen öffnen, Aussage prüfen, Datum notieren'))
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

b.append(para(f'**Schon erledigt: {nr("kaick")} van Kaick und Bachert, Der Radiologe (2016).** Volltext geprüft, '
              'Belege auf S. 993–994 (in deinem PDF Seite 1–2). Nichts zu tun.', after=160))

b.append(heading('Teil C: Freiwillig – das Blitz-Foto von 1899'))
b.append(para('Gemeint ist das berühmte Foto, auf dem Tesla 1899 in seinem Labor in Colorado Springs ruhig auf einem '
              'Stuhl sitzt und liest, während meterlange künstliche Blitze aus seinem Hochspannungssender durch den Raum '
              'schlagen. Aufgenommen hat es der Fotograf Dickenson V. Alley, gedruckt wurde es 1900 in «Century '
              'Magazine». Es ist eine Doppelbelichtung: Blitze und Tesla wurden getrennt aufgenommen und auf derselben '
              'Platte übereinander belichtet. Der Hinweis stammt aus der Video-Analyse, die du mir geschickt '
              'hast. Er steht nur als freiwilliger Satz auf Karte 11, nicht im Handout und nicht auf den Folien.',
              after=60))
b.append(items([
    f'**Prüfen:** bei Carlson {nr("carlson")} im Register unter «Alley», «Colorado Springs» oder «photographs». '
    'Ansehen kannst du das Foto bei der Public Domain Review («Nikola Tesla in his Laboratory») oder auf der '
    'Tesla-Seite von PBS.',
    '**Steht es bei Carlson:** Satz sagen, wenn auf Folie 11 Zeit bleibt. **Steht es nicht dort:** weglassen.',
], letters=False))
b.append(para('', after=100))

b.append(heading('Teil D: Selbst eintragen in Overleaf'))
b.append(items([
    'Seitenzahl: In main.tex in der angegebenen Zeile \\citeoffen{jonnes} durch \\cite[57]{jonnes} ersetzen; mehrere '
    'Seiten: \\cite[57--58]{jonnes}. Die Zeilennummern zeigt Overleaf links an.',
    'Datum einer Online-Quelle: in quellen.bib beim Eintrag urldate = {2026-12-05} setzen.',
    'Autor oder Datum ergänzen (National Geographic, SRF): in quellen.bib author = {Nachname, Vorname} und date = '
    '{2016-07} eintragen.',
    f'Endfassung: in main.tex Zeile {ENTWURF_ZEILE} «% \\entwurffalse» das Prozentzeichen löschen. Die roten «S. ?» '
    'verschwinden; '
    'wo noch \\citeoffen steht, erscheint der Verweis ohne Seite.',
    'Neu kompilieren («Recompile») und das PDF herunterladen. Schick mir danach main.tex und quellen.bib, damit Folien, '
    'Karten und Playbook dieselben Angaben bekommen.',
], letters=True))

build(ZIEL, b, 'Der Stromkrieg – Quellen-Checkliste')
