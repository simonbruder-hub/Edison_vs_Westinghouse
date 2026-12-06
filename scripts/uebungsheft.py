"""Übungsheft für die letzte Woche vor dem Vortrag (FHNW-Layout wie das Playbook).

Aufruf: python3 scripts/uebungsheft.py   → vorbereitung/Uebungsheft_Stromkrieg.docx
Stichworte und Fragen kommen aus karten.py, damit Heft, Karteikarten und Sprechernotizen übereinstimmen.
Quellennummern: {schluessel} wird zu [n], mit denselben Nummern wie in Handout und Folien.
"""
from xml.sax.saxutils import escape

from fhnw_docx import ROOT, build, heading, items, para, rich, table
from karten import ERSATZ, FRAGEN, HAUPTTEIL, KARTEN
from quellen import gemeinsame_zitate, offene_seitenzahlen

T = gemeinsame_zitate().text
STELLEN, QUELLEN_OFFEN, ENTWURF = offene_seitenzahlen()
LUECKE = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="160" w:lineRule="exact"/></w:pPr></w:p>'  # 8 pt Abstand
ZIEL = ROOT / 'vorbereitung' / 'Uebungsheft_Stromkrieg.docx'

# Pro Folie: was alle sehen, und der Kernsatz (meist der Folientitel als Satz)
FOLIEN = {
    'titel': ('Nachtbild New York 1889 über den ganzen Bildschirm; im Video gehen die Lichter an, dann erscheint der '
              'Titel.',
              '«New York 1889: Elektrisches Licht erobert die Stadt. Aber mit welchem Strom?»'),
    'these': ('Das Bild schrumpft (Morph), die These steht als Titel, daneben die Leitfrage.',
              '«Nicht der berühmtere Erfinder gewann, sondern das billigere System mit dem stärkeren Geldgeber.»'),
    'grafik': ('Linien für USA, Grossbritannien und Deutschland 1860–1913, grau die Jahre des Stromkriegs; per Klick '
               '«5 % → 78 %».',
               '«Zur Zeit des Stromkriegs überholten die USA Grossbritannien – und Strom trieb die Fabriken an.»'),
    'erfinder': ('Fotos von Edison und Tesla; per Klick Morgan (M) und Westinghouse (W) mit dem Schriftzug seiner '
                 'Firma.',
                 '«Hinter Edison stand Morgan, hinter Tesla Westinghouse.»'),
    'systeme': ('Schema: Gleichstrom vom Kraftwerk ins Quartier; per Klick Wechselstrom mit Trafo hoch, 40 km, Trafo '
                'tief; per Klick der Merksatz.',
                '«Gleichstrom war sicherer, Wechselstrom billiger.»'),
    'video': ('YouTube-Video «Tesla: Gegen den Strom», Ausschnitt 0:00–0:35.',
              '«Teslas Motor machte Wechselstrom auch für Fabriken brauchbar.»'),
    'motor': ('Fassung ohne Video: drei Felder (1 Drehfeld, 2 Motor, 3 Fabrik); sie erscheinen von selbst.',
              '«Teslas Motor machte Wechselstrom auch für Fabriken brauchbar.»'),
    'verlauf1': ('Zeitstrahl 1882, 1884, 1888, 1890; kleines Bild der Hinrichtung von 1890.',
                 '«1882 bis 1890: Aus Edisons Mitarbeiter wurde ein Rivale.»'),
    'verlauf2': ('Der Zeitstrahl rollt weiter: 1891, 1892, 1893, 1896.',
                 '«Bis 1896 setzte sich Teslas Wechselstrom durch – sogar Edisons Nachfolgefirma stieg um.»'),
    'warum': ('Drei Felder: 1 Kosten, 2 Kapital, 3 Kampagne.',
              '«Kosten und Kapital entschieden – die Kampagne verpuffte.»'),
    'europa': ('Balken für die Länge der Leitung: ein Quartier, 175 km, 40 km; per Klick Transformator und Drehfeld.',
               '«Wechselstrom war keine rein amerikanische Erfindung.»'),
    'mythen': ('Karikatur von 1880 (Edison gegen Brush); per Klick drei Mythen mit Befund.',
               '«Mythen machen aus einem Kampf von Firmen ein Duell zweier Männer.»'),
    'heute': ('Vier Felder: AC Steckdose, DC Gleichstrom zurück, T Tesla als Name, NY Edison bis 2007.',
              '«Wechselstrom prägt die Steckdose, Gleichstrom kehrt zurück.»'),
    'fazit': ('Wieder die nächtliche Stadt, abgedunkelt; zwei Spalten, die rechte per Klick; unten «Danke – Fragen?».',
              '«Gewonnen hat das billigere System mit dem stärkeren Geldgeber.» Danach der Schlusssatz.'),
}
assert set(FOLIEN) == set(HAUPTTEIL) | set(ERSATZ)


def nummern(lst, sz=20, keep=False):
    """Nummerierte Liste 1., 2., … (wie items(), nur mit Zahlen); keep=True hält sie auf einer Seite."""
    out = []
    for nr, t in enumerate(lst, 1):
        weiter = '<w:keepNext/>' if keep and nr < len(lst) else ''
        out.append(f'<w:p><w:pPr>{weiter}<w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs>'
                   f'<w:spacing w:after="60" w:line="264" w:lineRule="auto"/><w:ind w:left="720" w:hanging="360"/>'
                   f'</w:pPr>{rich(f"{nr}.", sz)}<w:r><w:tab/></w:r>{rich(T(t), sz)}</w:p>')
    return ''.join(out)


def punkte(lst):
    return items([T(x) for x in lst], letters=False)


def zeilen(rows):
    return [[T(zelle) for zelle in row] for row in rows]


b = []
b.append(para('Der Stromkrieg – Übungsheft', b=True, sz=36, jc='center', after=60))
b.append(para('Vortrag am 10. Dezember 2026 · 10 Minuten (geplant 8:50, gut 1 Minute Reserve) · 13 Folien',
              jc='center', after=200))
b.append(para('Mit diesem Heft übst du. Den ausformulierten Text pro Folie hat das Drehbuch. Im Vortrag hast du '
              'die Karteikarten in der Hand; Technik, Quellen und alle Fragen stehen im Playbook. Arbeite die Abschnitte der Reihe nach durch. Den Plan Tag für Tag findest du '
              'in Abschnitt 8. Keine Diskussion, keine Aufgaben für das Publikum: Nach dem Fazit kommen höchstens '
              'Fragen.', after=200))

b.append(heading('1. Die Geschichte in fünf Sätzen'))
b.append(para('Wenn du diese fünf Sätze frei erzählen kannst, hast du den Vortrag verstanden.', after=60, keep=True))
b.append(nummern(keep=True, lst=[
    'In den 1880er-Jahren kämpften zwei Stromsysteme um die USA: Edisons Gleichstrom und der Wechselstrom, für den '
    'Tesla den Motor und Westinghouse Geld und Fabriken lieferte.',
    'Gleichstrom galt als sicherer, kam aber nicht weit: Edison brauchte ein Kraftwerk pro Quartier.',
    'Wechselstrom liess sich mit dem Transformator auf hohe Spannung bringen und so billig über weite Strecken '
    'schicken; Teslas Drehfeldmotor machte ihn auch für Fabriken brauchbar.',
    'Edisons Lager machte mit Tierversuchen und dem elektrischen Stuhl Angst, doch Kosten und Kapital entschieden: '
    '1892 setzte sogar General Electric, Edisons Nachfolgefirma, auf Wechselstrom, und 1896 floss Strom von den '
    'Niagarafällen nach Buffalo.',
    'Billiger Strom und neue Grosskonzerne halfen den USA, Grossbritannien als grösste Industriemacht zu überholen; '
    'das Duell zweier Genies ist vor allem ein Mythos.',
]))
b.append(para('', after=100))

b.append(heading('2. Das musst du verstanden haben'))
for text in [
    '**Zwei Stromarten.** Gleichstrom fliesst immer in dieselbe Richtung, wie aus einer Batterie; Edisons Netz hatte '
    'rund 110 Volt. Wechselstrom ändert periodisch die Richtung: 50 Perioden pro Sekunde in der Schweiz (50 Hz), 60 '
    'in den USA.',
    '**Warum hohe Spannung billiger ist.** Leistung ist Spannung mal Strom. Der Verlust in der Leitung wächst mit dem '
    'Quadrat des Stroms (P = I² · R). Wer die Spannung verzehnfacht, braucht für dieselbe Leistung nur einen Zehntel '
    'des Stroms und verliert nur einen Hundertstel (Merksatz auf Folie 5). Bild zum Erklären: Spannung ist der Druck, '
    'Strom die Menge, die fliesst. Mit hohem Druck bringst du dieselbe Leistung mit wenig Menge durch die Leitung, '
    'also mit wenig Reibung.',
    '**Warum der Transformator nur mit Wechselstrom ging.** Ein Transformator braucht ein Magnetfeld, das sich ständig '
    'ändert, und das liefert nur Wechselstrom. Gleichstrom liess sich um 1890 nicht einfach und billig umspannen. Darum '
    'musste Edison mit '
    'niedriger Spannung verteilen und nah beim Kunden produzieren: ein Kraftwerk pro Quartier. Heute kann '
    'Leistungselektronik auch Gleichstrom umspannen; deshalb kehrt er zurück (HGÜ, Folie 12).',
    '**Was Tesla beitrug – und was nicht.** Tesla erfand ein Wechselstromsystem mit mehreren Phasen und dem '
    'Drehfeldmotor (Patente 1888). Damit taugte Wechselstrom nicht nur für Licht, sondern auch für Motoren in '
    'Fabriken. Nicht von Tesla: der Wechselstrom selbst und der Transformator (Gaulard und Gibbs); das Drehfeld fand '
    'Ferraris gleichzeitig. Wenn du «Teslas Wechselstrom» sagst, meinst du sein System.',
    '**Warum Wechselstrom gewann.** Drei Gründe, wie auf Folie 9: Kosten (wenige grosse Kraftwerke, auch Wasserkraft '
    'weit weg), Kapital (Westinghouse baute die Netze; ab 1892 setzte auch General Electric auf Wechselstrom), und die '
    'Angstkampagne verpuffte. Edisons Sicherheitsargument war nicht erfunden, aber es passte zu seinem Geschäft.',
    '**Was das mit der Weltmacht USA zu tun hat.** Genau in diesen Jahren überholten die USA Grossbritannien als '
    'grösste Industriemacht; 1913 hatten sie 32 % der Weltindustrie {bairoch}. Elektromotoren lieferten 1899 knapp '
    '5 %, 1929 rund 78 % der Antriebsleistung der US-Industrie {devine}. Aus dem Streit wuchsen Weltkonzerne (General '
    'Electric, Westinghouse), finanziert von Bankiers wie Morgan – typisch für das Gilded Age. Vorsicht: Das ist ein '
    'Zusammenhang, kein Beweis; auch Stahl, Bahn und der grosse Binnenmarkt zählten.',
    '**Mythen und Quellen.** Erzählt wird gern ein Duell zweier Genies. Die Quellen zeigen einen Kampf von Firmen, '
    'Geld und Patenten. Die drei Mythen auf Folie 11 (Elefant, 50’000 Dollar, Tesla allein) sind dein Beispiel für '
    'Quellenkritik.',
]:
    b.append(para(T(text), after=100))
b.append(para('', after=60))

b.append(heading('3. Folie für Folie: Kernsatz und Stichworte'))
b.append(para('Der Kernsatz ist das, was die Leute von der Folie mitnehmen sollen; meist steht er als Titel auf der '
              'Folie. Sag ihn in eigenen Worten, dann die Stichworte. Verlierst du den Faden: Kernsatz sagen, weiterklicken. '
              'Die Stichworte sind dieselben wie auf den Karteikarten; «Klick» heisst klicken.', sz=18, after=80))
def folienzeile(nr, key):
    k = KARTEN[key]
    sieht, kern = FOLIEN[key]
    links = f'**{nr} {k["folie"]}**\n{k["zeit"]}\n*{sieht}*'
    rechts = f'**Kernsatz:** {kern}\n' + '\n'.join(f'– {T(p)}' for p in k['punkte'])
    if k['weiter']:
        rechts += f'\n→ Überleitung: {T(k["weiter"])}'
    return [links, rechts]


zeilen_folien = []
for nr, key in enumerate(HAUPTTEIL, 1):
    zeilen_folien.append(folienzeile(nr, key))
    zeilen_folien += [folienzeile(nr, ersatz) for ersatz, ziel in ERSATZ.items() if ziel == key]
b.append(table(zeilen_folien, [2700, 6552], head=['Folie, Zeit und Bild', 'Das sagst du'], first_center=False, sz=18))
b.append(para('', after=160))

b.append(heading('4. Hintergrundwissen, das sitzen muss'))
b.append(para('**Personen**', after=40, keep=True))
b.append(table(zeilen([
    ['Thomas A. Edison', '1847–1931', 'Erfinder und Unternehmer (Labor in Menlo Park); Glühlampe 1879, Kraftwerk Pearl '
     'Street in New York 1882; setzte auf Gleichstrom.'],
    ['Nikola Tesla', '1856–1943', 'Ingenieur aus Smiljan (heute Kroatien); 1884 bei Edison; Drehfeldmotor, Patente 1888 '
     'an Westinghouse; starb 1943 in New York in Geldnot {kaick}.'],
    ['George Westinghouse', '1846–1914', 'Unternehmer aus Pittsburgh, reich geworden mit der Druckluftbremse für '
     'Eisenbahnen; kaufte die US-Rechte am Transformator und Teslas Patente, baute die Wechselstromnetze.'],
    ['J. P. Morgan', '1837–1913', 'Bankier in New York; finanzierte Edison und fädelte 1892 die Fusion zu General '
     'Electric ein.'],
    ['Harold P. Brown', '–', 'Elektroingenieur; führte 1888–1890 die Kampagne gegen Wechselstrom: öffentliche '
     'Tierversuche, elektrischer Stuhl {hughes58}.'],
    ['William Kemmler', '1860–1890', 'verurteilter Mörder; 1890 in Auburn (Staat New York) als erster Mensch auf dem '
     'elektrischen Stuhl hingerichtet.'],
    ['John Feeks', '† 1889', 'Leitungsarbeiter der Western Union; starb im Oktober 1889 vor vielen Zuschauern in den '
     'Leitungen über Manhattan {essig}.'],
    ['Charles Brush', '1849–1929', 'Pionier der Bogenlampe aus Cleveland (Strassenbeleuchtung); um 1880 Edisons Rivale '
     'beim elektrischen Licht (Karikatur auf Folie 11).'],
    ['Gaulard und Gibbs', '–', 'Lucien Gaulard (Frankreich) und John D. Gibbs (England) bauten einen Transformator; '
     'Westinghouse kaufte die US-Rechte {jonnes}.'],
    ['Galileo Ferraris', '1847–1897', 'Physiker in Turin; fand das Drehfeld zur selben Zeit wie Tesla {carlson}.'],
    ['Charles E. L. Brown', '1863–1924', 'Ingenieur der Maschinenfabrik Oerlikon; baute die Übertragung '
     'Lauffen–Frankfurt 1891 mit und gründete im selben Jahr mit Walter Boveri die BBC in Baden, heute ABB {steig}.'],
]), [2300, 1300, 5652], head=['Person', 'Lebensdaten', 'Rolle'], first_center=False, sz=18, keep=True))
b.append(para('', after=100))

b.append(para('**Jahreszahlen** (fett: muss sitzen)', after=40, keep=True))
b.append(table(zeilen([
    ['1879', 'Edison stellt eine brauchbare Glühlampe vor.'],
    ['**1882**', 'Pearl Street in New York: Edisons erstes Kraftwerk, Gleichstrom für 85 Kunden und 400 Lampen {pearl}.'],
    ['**1884**', 'Tesla kommt nach New York und arbeitet sechs Monate für Edison {kaick}.'],
    ['**1888**', 'Teslas Patente für den Drehfeldmotor; im Juli kauft Westinghouse sie {kaick}. Brown beginnt die '
     'Kampagne mit öffentlichen Tierversuchen {hughes58}.'],
    ['1889', 'Edison schreibt gegen Hochspannung {edison89}; im Oktober stirbt John Feeks in den Leitungen über '
     'Manhattan {essig}.'],
    ['**1890**', 'Auburn: William Kemmler, erste Hinrichtung auf dem elektrischen Stuhl {essig}.'],
    ['1891', 'Westinghouse in Geldnot, Tesla verzichtet auf Lizenzgebühren {carlson}. Lauffen–Frankfurt: Drehstrom '
     'über 175 km {steig}. Gründung der BBC in Baden.'],
    ['**1892**', 'Edisons Firma und Thomson-Houston werden General Electric, mit Morgan {jonnes}.'],
    ['**1893**', 'Weltausstellung in Chicago mit Teslas System, gebaut von Westinghouse {kaick}.'],
    ['**1896**', 'Strom von den Niagarafällen fliesst rund 40 km nach Buffalo; GE und Westinghouse teilen ihre Patente '
     '{jonnes}.'],
    ['1903', 'Die Elefantenkuh Topsy wird im Luna Park auf Coney Island getötet, ohne Edison {topsy}.'],
    ['1919', 'Teslas Erinnerungen «My Inventions», mit der Stelle zu den 50’000 Dollar {tesla19}.'],
    ['1931', 'Edison stirbt; Tesla kritisiert in der New York Times seine Methode {nyt31}.'],
    ['1943', 'Tesla stirbt in New York {kaick}.'],
    ['1954', 'Erste kommerzielle HGÜ-Leitung, nach Gotland in Schweden {gotland}.'],
    ['1960', '«Tesla» wird die Einheit der magnetischen Flussdichte {kaick}.'],
    ['2003', 'Gründung des Autoherstellers Tesla {kaick}.'],
    ['**2007**', 'Con Edison schaltet in Manhattan den letzten Gleichstromanschluss ab {lee}.'],
    ['2028', 'SuedLink soll Windstrom über rund 700 km nach Süddeutschland bringen {bnetza}.'],
]), [1100, 8152], sz=18, keep=True))
b.append(para('', after=100))

b.append(para('**Zahlen**', after=40, keep=True))
b.append(table(zeilen([
    ['rund 110 V', 'Spannung in Edisons Gleichstromnetz.'],
    ['ein Quartier', 'So weit reichte ein Gleichstromkraftwerk; bei Pearl Street eine Viertelquadratmeile, gut 0,6 km² '
     '{pearl}.'],
    ['10 → 1/10 → 1/100', 'Merksatz: 10-fache Spannung, ein Zehntel des Stroms, ein Hundertstel des Verlusts.'],
    ['175 km', 'Lauffen–Frankfurt 1891 {steig}.'],
    ['rund 40 km', 'Niagara–Buffalo 1896 {jonnes}.'],
    ['22,9 % / 14,7 %', 'Anteil an der Weltindustrie 1880: Grossbritannien / USA {bairoch}.'],
    ['32 %', 'Anteil der USA 1913, mehr als Grossbritannien (13,6 %) und Deutschland (14,8 %) zusammen {bairoch}.'],
    ['5 % → 78 %', 'Anteil der Elektromotoren an der Antriebsleistung der US-Industrie, 1899 und 1929 {devine}.'],
    ['120 V / 60 Hz', 'Steckdose in den USA; in der Schweiz 230 V / 50 Hz {iec}.'],
]), [2300, 6952], first_center=False, sz=18, keep=True))
b.append(para('', after=100))

b.append(para('**Begriffe**', after=40, keep=True))
b.append(punkte([
    '**Spannung** (Volt) ist der «Druck» im Stromkreis, **Strom** (Ampere) die Menge, die fliesst. **Leistung** '
    '(Watt) = Spannung × Strom.',
    '**Drehstrom:** Wechselstrom mit drei Phasen; er erzeugt im Motor ein Drehfeld. Teslas Motoren liefen mit '
    'mehreren Phasen; heute ist Drehstrom im Netz Standard.',
    '**HGÜ:** Hochspannungs-Gleichstrom-Übertragung, heute für sehr lange Leitungen und Seekabel.',
    '**Patentabkommen:** Firmen teilen ihre Patente, statt vor Gericht zu streiten (GE und Westinghouse ab 1896).',
    '**Pfadabhängigkeit:** Ein früher Standard bleibt, weil alles darauf gebaut ist, z. B. 120 V und 60 Hz in den '
    'USA {david92}.',
    '**Gilded Age, Robber Barons, Transformator, Drehfeldmotor:** siehe Glossar im Handout.',
]))
b.append(para('', after=100))

b.append(para('**Stolpersteine: so sagst du es richtig**', after=40, keep=True))
b.append(punkte([
    '«Teslas Wechselstrom» heisst: Teslas System mit dem Drehfeldmotor. Den Wechselstrom selbst hat Tesla nicht '
    'erfunden; sonst widersprichst du deiner eigenen Mythen-Folie.',
    'Gestritten haben vor allem die Firmen: Edisons Lager gegen Westinghouse. Tesla lieferte die Patente.',
    'Die Tierversuche machte Harold P. Brown, aber mit Hilfe aus Edisons Labor {hughes58}. Sag also nicht, Edison habe '
    'nichts damit zu tun gehabt.',
    'Topsy starb 1903, lange nach dem Stromkrieg und ohne Edison; seine Filmfirma filmte nur {topsy}.',
    'Der Generator für den elektrischen Stuhl stammte von Westinghouse, aber Brown hatte ihn gegen dessen Willen '
    'beschafft {hughes58}.',
    'Die Grafik zeigt Schätzwerte für Stichjahre: einen Zusammenhang, keinen Beweis.',
    '60 Hz und 50 Hz: Die Herkunft ist in der Literatur nicht ganz sicher; erkläre sie nur vorsichtig.',
]))
b.append(para('', after=160))

b.append(heading('5. Selbsttest'))
b.append(para('Beantworte jede Frage laut, in höchstens 30 Sekunden. Die Antworten stehen in den Abschnitten 1 bis 4.',
              after=60, keep=True))
b.append(nummern(keep=True, lst=[
    'Worin unterscheiden sich Gleich- und Wechselstrom?',
    'Warum spart hohe Spannung Verluste? Sag den Merksatz.',
    'Warum brauchte Edison ein Kraftwerk pro Quartier?',
    'Was hat Tesla erfunden – und was nicht?',
    'Welche Rolle spielten Westinghouse und Morgan?',
    'Nenne die drei Gründe, warum Wechselstrom gewann.',
    'Was zeigt der Stromkrieg über den Aufstieg der USA, und wo musst du vorsichtig sein?',
    'Was geschah 1882, 1884, 1888, 1890, 1892, 1893 und 1896?',
    'Welche drei Mythen gibt es, und was sagen die Quellen?',
    'Wie lautet dein Schlusssatz?',
]))
b.append(para('', after=160))

b.append(heading('6. Wahrscheinliche Fragen'))
b.append(para('Eine Diskussion gibt es nicht, aber nach «Danke – Fragen?» kann der Dozent oder jemand aus der Klasse '
              'nachfragen. Übe diese Antworten laut; weitere Fragen stehen im Playbook.', after=80))
for oft, q, a in FRAGEN:
    if oft:
        b.append(para(q, b=True, after=20, keep=True))
        b.append(para(T(a), after=100))
b.append(para('Weisst du etwas nicht: «Gute Frage, das habe ich nicht untersucht – ich schaue nach.» Das ist besser '
              'als raten.', after=160))

if ENTWURF and STELLEN:
    HANDOUT_PUNKT = (
        f'**Handout fertig machen (bis 8. Dezember).** Im Handout stehen noch {STELLEN} rote «S. ?» bei '
        f'{QUELLEN_OFFEN} Quellen: Dort fehlen Seitenzahlen. Trag ein, was du findest (was wo steht: '
        'Quellen-Checkliste). Devine {devine} und Tesla {tesla19} sind frei im Netz, Cole und Chandler {cole} hast du '
        'als PDF, die Bücher gibt es über swisscovery. Danach in main.tex bei «% \\entwurffalse» das Prozentzeichen '
        'löschen: Die roten Marken verschwinden. Drucke nie die Fassung mit den roten Fragezeichen.')
else:
    HANDOUT_PUNKT = ('**Handout vor dem Drucken durchsehen.** Es ist auf Endfassung gestellt, ohne rote Marken'
                     + (f'; {STELLEN} Verweise stehen ohne Seitenzahl.' if STELLEN else '.'))
b.append(heading('7. Nachlesen und erledigen'))
b.append(nummern([
    HANDOUT_PUNKT,
    '**Zwei Zitate im Original lesen (20 Min.).** Edison 1889 {edison89}: «There is no plea which will justify the use '
    'of high-tension and alternating currents …» und Tesla 1919 {tesla19}: «the Manager had promised me fifty thousand '
    'dollars …». Du gibst beide sinngemäss wieder; fragt jemand nach, solltest du den Wortlaut kennen.',
    '**Mythen-Folie absichern (25 Min.).** Edison Papers «The Current Wars» {edpCW} und «Myth Buster: Topsy» {topsy}, '
    'beide online.',
    '**Blitz-Foto von 1899, nur wenn du es sagen willst.** Bei Carlson {carlson} im Kapitel zu Colorado Springs '
    'nachsehen, dass das Foto eine Doppelbelichtung ist. Findest du es nicht, lässt du den Satz weg.',
    '**Wenn Zeit bleibt.** Jonnes {jonnes}: die Kapitel zu 1888–1896 (Kampagne, Chicago, Niagara). Cole und Chandler '
    '{cole}: Einleitung und Schluss, für Folie 9.',
]))
b.append(para('Nicht nötig: mehr Technik als der Merksatz auf Folie 5, die Romane und die Filme.', after=160))

b.append(heading('8. Übungsplan bis zum 10. Dezember'))
b.append(table([
    ['Mi 2.12.', 'Abschnitte 1 und 2 lesen. Folien einmal durchklicken und bei jeder Folie nur den Kernsatz laut sagen '
     '(Abschnitt 3).', '45 Min.'],
    ['Do 3.12.', 'Abschnitt 4 lernen, Selbsttest laut (Abschnitt 5). Entscheiden, wie du das Handout fertig machst '
     '(Abschnitt 7, Punkt 1).', '45 Min.'],
    ['Fr 4.12.', '1. Durchlauf: stehend, laut, mit Karteikarten, Klicks und Stoppuhr. Zeiten an den Zeitmarken unten '
     'notieren, Hänger markieren. Danach Abschnitt 7, Punkte 2 und 3.', '60 Min.'],
    ['Sa 5.12.', '2. Durchlauf. Danach die Fragen aus Abschnitt 6 laut beantworten und die Aussprache einmal '
     'durchgehen (letzte Karteikarten).', '45 Min.'],
    ['So 6.12.', 'Pause. Höchstens die Kernsätze im Kopf durchgehen.', '–'],
    ['Mo 7.12.', '3. Durchlauf mit dem Handy aufnehmen und anhören: Tempo, Pausen, Füllwörter. Handout fertig '
     'machen.', '45 Min.'],
    ['Di 8.12.', '4. Durchlauf vor jemandem. Frag danach: Was ist hängen geblieben? Ist klar, warum hohe Spannung '
     'billiger ist? Wenn möglich die Technik im Raum testen.', '45 Min.'],
    ['Mi 9.12.', '5. Durchlauf, nur noch Feinschliff. Karteikarten (Seiten 1–4) und Handout drucken; Folien auf '
     'USB-Stick, zusätzlich als PDF.', '45 Min.'],
    ['Do 10.12.', 'Morgens Einstieg, Kernsätze und Schlusssatz einmal laut. Früh im Raum: Folien starten, Video und '
     'Internet testen; ohne Internet nimmst du die Fassung ohne Video. Handout erst am Schluss verteilen.', '20 Min.'],
], [1300, 6852, 1100], head=['Tag', 'Was', 'Dauer'], sz=18, keep=True))
b.append(LUECKE)

b.append(para('**Zeitmarken für die Stoppuhr**', after=40, keep=True))
b.append(table([
    ['Folie 3', '0:55', 'Später als 1:20: Folie 3 nur mit 1913, ohne die Zahlen zu den Fabriken.'],
    ['Folie 6', '2:55', 'Später als 3:25: Video weglassen; ein Satz zu Teslas Motor genügt.'],
    ['Folie 9', '5:10', 'Später als 5:40: Folie 10 nur mit Lauffen–Frankfurt.'],
    ['Folie 11', '6:20', 'Später als 6:50: Folie 12 nur mit Steckdose und Con Edison.'],
    ['Folie 13', '7:50', 'Das Fazit nie kürzen: beide Spalten und der Schlusssatz.'],
    ['Ende', '8:50', 'Bis 10:00 bleibt gut 1 Minute Reserve für langsameres Sprechen oder eine Frage.'],
], [1300, 1000, 6952], head=['Bei', 'Zeit', 'Wenn du zurückliegst'], sz=18, keep=True))
b.append(para('Mehr als 30 Sekunden zu früh: langsamer sprechen, Pausen machen; auf Folie 11 passt dann der Satz zum '
              'Blitz-Foto.', sz=18, after=100))

b.append(para('**Tipps zum Üben**', after=40, keep=True))
b.append(punkte([
    'Einstieg (Folien 1 und 2) und Schlusssatz fast wörtlich lernen; dazwischen frei nach den Karten.',
    'Nur laut und stehend gesprochene Durchläufe zählen, mit Klicks. Sprich zu den Leuten, nicht zur Leinwand.',
    'Wer nervös ist, spricht schneller: Übe lieber etwas langsamer.',
]))

build(ZIEL, b, 'Der Stromkrieg – Übungsheft')
