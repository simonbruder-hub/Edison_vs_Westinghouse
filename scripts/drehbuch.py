"""Drehbuch: was du pro Folie sagst (ausformuliert) und was du dazu wissen musst.

Aufruf: python3 scripts/drehbuch.py   → vorbereitung/Drehbuch_Stromkrieg.docx
Zeitfenster und Überleitungen kommen aus karten.py (wie Karteikarten und Sprechernotizen).
[Text in eckigen Klammern] ist Regie: wird fett gesetzt und nicht als Sprechzeit gezählt.
"""
import re

from fhnw_docx import ROOT, build, heading, items, para
from karten import ERSATZ, HAUPTTEIL, KARTEN
from quellen import gemeinsame_zitate

T = gemeinsame_zitate().text
ZIEL = ROOT / 'vorbereitung' / 'Drehbuch_Stromkrieg.docx'
TEMPO = 130  # Wörter pro Minute, ruhiges Vortragstempo

# Pro Folie: Titel auf der Folie, Sekunden Video, Sprechtext (Absätze), freiwilliger Satz, Wissen
DREHBUCH = {
    'titel': dict(titel='Der Stromkrieg (Titelbild)', video=11, text=[
        '[Die Folie kommt aus Schwarz. Warten, bis es ruhig ist.]',
        'Guten Tag zusammen. Wer kennt Nikola Tesla? Hand hoch. [kurz warten] Und wer kennt George Westinghouse? '
        '[kurz warten]',
        '[Klick: Das Video läuft 11 Sekunden ohne Ton. Nicht reden, wirken lassen.]',
        'New York, 1889: Elektrisches Licht erobert die Stadt. Aber mit welchem Strom?',
    ], wissen=[
        'Das Bild ist ein Stich von William Allen Rogers für «Harper’s Weekly», 1889 {natgeo}. Kamerafahrt, Abdunkeln '
        'und Aufleuchten im Video sind eigene Bearbeitung (Bildnachweis auf der letzten Folie).',
        'Der Untertitel nennt Westinghouse, weil der eigentliche Gegner von Edisons Firma die Firma von Westinghouse war.',
    ]),
    'these': dict(titel='Nicht der berühmtere Erfinder gewann, sondern das billigere System', text=[
        '[Morph: Das Bild schrumpft, die These erscheint.]',
        'Meine Leitfrage steht rechts: Warum setzte sich Teslas Wechselstrom gegen Edisons Gleichstrom durch – und was '
        'zeigt das über den Aufstieg der USA?',
        'Meine These steht oben: Nicht der berühmtere Erfinder hat gewonnen, sondern das billigere System mit dem '
        'stärkeren Geldgeber.',
    ], wissen=[
        '«Teslas Wechselstrom» meint sein System mit dem Drehfeldmotor. Den Wechselstrom selbst hat Tesla nicht erfunden '
        '(Folie 11).',
        'Mögliche Frage: «Morgan war doch reicher als Westinghouse?» Antwort: Morgan setzte auf ein Geschäft, nicht auf '
        'Edison als Person. Nach der Fusion 1892 baute auch General Electric Wechselstrom; ab da stand das grosse '
        'Kapital hinter Wechselstrom {jonnes}.',
    ]),
    'grafik': dict(titel='Zur Zeit des Stromkriegs überholten die USA Grossbritannien', text=[
        'Die Grafik zeigt den Anteil an der Industrieproduktion der Welt. 1880 lag Grossbritannien mit knapp 23 Prozent '
        'vorn, die USA hatten knapp 15. 1913 hatten die USA 32 Prozent – mehr als Grossbritannien und Deutschland '
        'zusammen.',
        '[Klick] Gleichzeitig wurde Strom zum Antrieb der Fabriken: 1899 lieferten Elektromotoren knapp 5 Prozent der '
        'Antriebsleistung, 1929 schon 78.',
        'Das ist ein Zusammenhang, kein Beweis: Auch Stahl, Bahn und der grosse Binnenmarkt zählten.',
    ], wissen=[
        'Die Werte sind Schätzungen von Paul Bairoch für die Stichjahre 1860, 1880, 1900 und 1913 {bairoch}; die Linien '
        'verbinden nur diese Punkte. Genau: 1880 Grossbritannien 22,9 %, USA 14,7 %; 1913 USA 32,0 %, Grossbritannien '
        '13,6 %, Deutschland 14,8 %.',
        '5 % → 78 %: Anteil der Elektromotoren an der gesamten Antriebsleistung (PS) der US-Industrie, nach Devine '
        '{devine}.',
    ]),
    'erfinder': dict(titel='Hinter Edison stand Morgan, hinter Tesla Westinghouse', text=[
        'Links Thomas Edison: Erfinder und Unternehmer, bekannt für Glühlampe und Gleichstromnetz.',
        'Rechts Nikola Tesla aus Smiljan im heutigen Kroatien. Er arbeitete 1884 ein halbes Jahr für Edison, dann '
        'trennten sie sich. 1931 kritisierte er Edisons Methode: viel Probieren, wenig Theorie.',
        '[Klick] Entscheidend sind aber die Geldgeber: Hinter Edison stand der Bankier J. P. Morgan, hinter Tesla der '
        'Unternehmer George Westinghouse. Er kaufte 1888 Teslas Patente und baute damit die Netze.',
    ], wissen=[
        'Lebensdaten: Edison 1847–1931, Tesla 1856–1943, Westinghouse 1846–1914 (reich geworden mit der Druckluftbremse '
        'für Eisenbahnen), Morgan 1837–1913.',
        'Teslas Kritik erschien am Tag nach Edisons Tod in der New York Times: «… a little theory and calculation would '
        'have saved him ninety per cent of his labor» {nyt31}.',
        'Westinghouse kaufte die Patente im Juli 1888 {kaick}.',
    ]),
    'systeme': dict(titel='Gleichstrom war sicherer, Wechselstrom billiger', text=[
        'Edisons Gleichstrom hatte rund 110 Volt. Das galt als sicher. Aber der Strom kam nicht weit: Edison brauchte ein '
        'Kraftwerk pro Quartier und viel Kupfer.',
        '[Klick] Wechselstrom lässt sich mit dem Transformator hochsetzen, über weite Strecken schicken und vor der Stadt '
        'wieder heruntersetzen. Dann reichen wenige grosse Kraftwerke, auch Wasserkraft weit weg.',
        'Edison hielt dagegen: 1889 schrieb er, nichts rechtfertige Hochspannung. Im selben Herbst starb in New York ein '
        'Arbeiter in den Leitungen über der Strasse.',
        '[Klick] Der Merksatz: zehnfache Spannung, ein Zehntel des Stroms, ein Hundertstel des Verlusts. Fair bleiben: '
        'Edisons Sorge war echt – und sie passte zu seinem Geschäft.',
    ], wissen=[
        'Merksatz: Leistung P = U · I, Leitungsverlust P_V = I² · R. Gleiche Leistung, gleiche Leitung: 10-fache Spannung '
        '→ 1/10 des Stroms → 1/100 des Verlusts.',
        'Der Transformator braucht ein Magnetfeld, das sich ändert; das liefert nur Wechselstrom. Gleichstrom liess sich '
        'um 1890 nicht einfach und billig umspannen.',
        'Der Arbeiter war John Feeks, Leitungsarbeiter der Western Union, Oktober 1889 {essig}. Edisons Aufsatz erschien '
        'im November 1889 in der North American Review {edison89}.',
        'Mögliche Frage: «War Wechselstrom gefährlicher?» Teilweise ja: Bei gleicher Spannung löst Wechselstrom mit 50 '
        'oder 60 Hz leichter Herzkammerflimmern aus. Gefährlich ist vor allem die Hochspannung; darum wird sie vor dem '
        'Haus heruntertransformiert.',
    ]),
    'video': dict(titel='Teslas Motor: Wechselstrom für die Fabrik (Fassung mit Video)', video=35, text=[
        'Teslas Drehfeldmotor von 1888 machte Wechselstrom auch für Fabriken brauchbar. Dazu 35 Sekunden Film.',
        '[Klick direkt auf das Video, nicht auf die Leertaste. Der Ausschnitt läuft 35 Sekunden und hält von selbst an; '
        'er braucht Internet.]',
        'Filme machen aus Tesla gern einen Helden.',
    ], wissen=[
        'Video: «Tesla: Gegen den Strom», YouTube (youtu.be/nQBeuDoOgL8), Ausschnitt 0:00–0:35. Läuft es nicht: Link '
        'unter dem Video anklicken oder einfach weiter; ohne Internet nimmst du die Fassung ohne Video.',
        'Teslas System: mehrere Phasen und der Drehfeldmotor (Induktionsmotor). Heute ist Drehstrom mit drei Phasen im '
        'Netz Standard.',
    ]),
    'motor': dict(titel='Teslas Motor: Wechselstrom für die Fabrik (Fassung ohne Video)', text=[
        'Teslas wichtigster Beitrag war nicht der Wechselstrom selbst, sondern ein Motor dafür. [Die drei Felder '
        'erscheinen von selbst.]',
        'Erstens das Drehfeld: Mehrere zeitlich versetzte Wechselströme erzeugen ein Magnetfeld, das sich dreht.',
        'Zweitens der Motor: Das drehende Feld nimmt den Läufer mit. 1888 bekam Tesla dafür Patente, im Juli kaufte sie '
        'Westinghouse.',
        'Drittens die Fabrik: Jetzt trieb Wechselstrom nicht mehr nur Lampen an, sondern Maschinen. Zur Erinnerung an '
        'Folie 3: 1929 lieferten Elektromotoren 78 Prozent der Antriebsleistung.',
    ], wissen=[
        'Das Drehfeld fand Galileo Ferraris in Turin zur selben Zeit wie Tesla {carlson}; darum erwähnst du ihn auf '
        'Folie 10 und 11.',
        'Läufer heisst der drehende Teil des Motors (Rotor).',
    ]),
    'verlauf1': dict(titel='1882–1890: Aus Edisons Mitarbeiter wurde ein Rivale', text=[
        '1882 eröffnete Edison in New York sein Kraftwerk an der Pearl Street: Gleichstrom für 85 Kunden und 400 Lampen.',
        '1884 kam Tesla zu Edison; nach sechs Monaten trennten sie sich.',
        '1888 kaufte Westinghouse Teslas Patente. Im selben Jahr startete Edisons Lager eine Kampagne: Der Ingenieur '
        'Harold Brown tötete öffentlich Hunde mit Wechselstrom, um zu zeigen, wie gefährlich er sei.',
        '1890 folgte in Auburn die erste Hinrichtung auf dem elektrischen Stuhl. Den Generator von Westinghouse hatte '
        'Brown gegen dessen Willen beschafft.',
    ], wissen=[
        'Brown führte im Juli 1888 am Columbia College in New York Hunde vor; später machte er Versuche in Edisons Labor '
        'in West Orange, mit Hilfe von Edisons Mitarbeiter Arthur Kennelly {hughes58}.',
        'Die erste Hinrichtung: William Kemmler, 6. August 1890, Gefängnis Auburn im Staat New York {essig}.',
        'Edison selbst hielt sich im Hintergrund, aber sein Labor half Brown. Sag also nicht, Edison habe nichts damit '
        'zu tun gehabt.',
    ]),
    'verlauf2': dict(titel='1891–1896: Teslas Wechselstrom setzte sich durch', text=[
        '[Der Zeitstrahl rollt von selbst weiter.]',
        '1891 geriet Westinghouse in Geldnot, und Tesla verzichtete auf seine Lizenzgebühren.',
        '1892 fusionierten Edisons Firma und Thomson-Houston zu General Electric, eingefädelt von Banken um Morgan. '
        'Edisons Name verschwand, und auch GE setzte jetzt auf Wechselstrom.',
        '1893 versorgte Westinghouse die Weltausstellung in Chicago mit Teslas System. Und 1896 floss Strom von den '
        'Niagarafällen rund 40 Kilometer weit nach Buffalo.',
    ], wissen=[
        'Die Lizenzgebühr war ein Betrag pro PS der verkauften Motoren; den Verzicht 1891 prüfst du bei Carlson '
        '{carlson} (Quellen-Checkliste).',
        'Ab 1896 teilten General Electric und Westinghouse ihre Patente und beherrschten den Markt {jonnes}.',
        'Niagara–Buffalo: rund 26 Meilen, also gut 40 km, ab November 1896 {jonnes}.',
    ]),
    'warum': dict(titel='Kosten und Kapital entschieden – die Kampagne verpuffte', text=[
        'Drei Gründe. [Die Felder erscheinen von selbst.]',
        'Erstens die Kosten: hohe Spannung, wenig Verlust, also wenige grosse Kraftwerke statt eines pro Quartier.',
        'Zweitens das Kapital: Im Gilded Age regelte der Staat kaum etwas. Bankiers wie Morgan finanzierten die Firmen, '
        'und Westinghouse investierte.',
        'Drittens verpuffte die Kampagne: Westinghouse ignorierte sie zuerst, bestritt dann die Vorwürfe und widerlegte '
        'sie schliesslich mit besserer Technik.',
    ], wissen=[
        'Gilded Age («vergoldetes Zeitalter», etwa 1870–1900), benannt nach einem Roman von Mark Twain: an der '
        'Oberfläche Wachstum und Reichtum, darunter Korruption und Ungleichheit. Robber Barons («Raubritter») ist ein '
        'abschätziger Name für mächtige Unternehmer und Bankiers.',
        'Die drei Schritte von Westinghouse beschreiben Cole und Chandler (2019) {cole}.',
    ]),
    'europa': dict(titel='Wechselstrom war keine rein amerikanische Erfindung', text=[
        '1891 übertrugen die Maschinenfabrik Oerlikon und die AEG Drehstrom über 175 Kilometer von Lauffen nach '
        'Frankfurt – fünf Jahre vor Niagara–Buffalo mit 40 Kilometern.',
        '[Klick] Auch die Ideen kamen aus Europa: Den Transformator entwickelten Gaulard und Gibbs; Westinghouse kaufte '
        'die US-Rechte. Und das Drehfeld fand Galileo Ferraris in Turin zur selben Zeit wie Tesla.',
    ], freiwillig='Charles Brown, der Ingenieur aus Oerlikon, gründete im selben Jahr in Baden die BBC, die heutige ABB.',
        wissen=[
        'Charles E. L. Brown baute die Übertragung für die Maschinenfabrik Oerlikon mit; 1891 gründete er mit Walter '
        'Boveri die BBC in Baden, die 1988 mit ASEA zu ABB wurde {steig}.',
        'Gaulard war Franzose, Gibbs Engländer; Ferraris war Physiker in Turin.',
    ]),
    'mythen': dict(titel='Mythen machen den Stromkrieg zum Duell', text=[
        'Schon dieses Bild von 1880 zeigt Edison im Zweikampf, aber mit Charles Brush, einem Pionier der Bogenlampe, '
        'Jahre vor Tesla. 1892 landeten beide Firmen in General Electric.',
        '[Klick] Mythos eins: Edison habe einen Elefanten getötet. Die Tierversuche machte Brown, und die Elefantenkuh '
        'Topsy starb erst 1903, ohne Edison.',
        '[Klick] Mythos zwei: Edison habe Tesla um 50’000 Dollar geprellt. In Teslas eigenem Bericht von 1919 machte '
        '«der Manager» das Versprechen, nicht Edison.',
        '[Klick] Mythos drei: Tesla habe den Wechselstrom allein erfunden. Den Transformator gab es schon in Europa, das '
        'Drehfeld fand Ferraris zur selben Zeit.',
    ], freiwillig='Auch Tesla inszenierte sich: Das berühmte Blitz-Foto von 1899 ist eine Doppelbelichtung. '
                  '[Nur sagen, wenn du es bei Carlson bestätigt hast.]',
        wissen=[
        'Die Karikatur ist «The Electric Light» von Currier & Ives, 1880 {met}. Brushs Firma kaufte 1889 '
        'Thomson-Houston {ech}.',
        'Topsy wurde 1903 im Luna Park auf Coney Island getötet; Edisons Filmfirma filmte, Edison selbst war nicht '
        'beteiligt {topsy}.',
        'Teslas Satz von 1919: «The Manager had promised me fifty thousand dollars … but it turned out to be a practical '
        'joke» {tesla19}. Die Version mit Edison als Sprecher stammt aus späteren Erzählungen.',
        'Das Blitz-Foto: Tesla sitzt 1899 in seinem Labor in Colorado Springs, während künstliche Blitze durch den Raum '
        'schlagen; Fotograf Dickenson V. Alley, gedruckt 1900 in «Century Magazine».',
    ]),
    'heute': dict(titel='Wechselstrom prägt die Steckdose, Gleichstrom kehrt zurück', text=[
        'Aus jeder Steckdose kommt Wechselstrom: in den USA 120 Volt und 60 Hertz, bei uns 230 Volt und 50 Hertz.',
        'Gleichzeitig kehrt Gleichstrom zurück: Akkus, Solaranlagen und E-Autos arbeiten damit, und für sehr lange '
        'Leitungen nutzt man seit 1954 Hochspannungs-Gleichstrom. In Deutschland soll SuedLink ab 2028 Windstrom in den '
        'Süden bringen.',
        'Tesla ist heute eine Einheit, ein Autohersteller und eine Ladestecker-Norm.',
        'Und die Pointe: Edisons Gleichstrom floss in Manhattan noch bis 2007.',
    ], wissen=[
        'Warum Gleichstrom zurückkehrt: Leistungselektronik kann ihn heute umspannen, und über sehr lange Strecken und in '
        'Seekabeln verliert Hochspannungs-Gleichstrom (HGÜ) weniger. 1954: Gotland in Schweden, gebaut von ASEA '
        '{gotland}; SuedLink: rund 700 km {bnetza}.',
        'Die Einheit Tesla (T) für die magnetische Flussdichte gibt es seit 1960; MRI-Geräte arbeiten mit 0,35 bis 3 T '
        '{kaick}. Teslas Ladestecker wird in den USA zur Norm SAE J3400 {nacs}.',
        'Con Edison schaltete den letzten Gleichstromanschluss am 14. November 2007 ab, 125 Jahre nach Pearl Street '
        '{lee}.',
    ]),
    'fazit': dict(titel='Gewonnen hat das billigere System mit dem stärkeren Geldgeber', text=[
        'Warum setzte sich Teslas System durch? Weil Wechselstrom über weite Strecken billiger war: hohe Spannung, wenige '
        'grosse Kraftwerke. Edisons Sorge um die Sicherheit war echt, aber entschieden haben Kosten und Kapital.',
        '[Klick] Und was zeigt das über die USA? Billiger Strom und neue Grosskonzerne wie General Electric und '
        'Westinghouse trugen den Aufstieg zur grössten Industriemacht. Und Standards aus dieser Zeit bleiben lange, bis zu '
        'den 120 und 230 Volt in unseren Steckdosen.',
        '[Pause] Edison hatte den Namen, Tesla die Technik. Gewonnen hat das System mit dem Geld dahinter.',
        '[Pause] Danke – gibt es Fragen?',
    ], wissen=[
        'Pfadabhängigkeit: Ein früher Standard bleibt, weil alles darauf gebaut ist, etwa 120 V und 60 Hz {david92}.',
        'Wer gewonnen hat: das System Wechselstrom und die Firmen Westinghouse und General Electric. Edison verlor 1892 '
        'die Kontrolle über seine Firma; Tesla starb 1943 in Geldnot {kaick}.',
        'Die wahrscheinlichen Fragen mit Antworten stehen im Übungsheft, Abschnitt 6.',
    ]),
}
assert set(DREHBUCH) == set(HAUPTTEIL) | set(ERSATZ)


def ohne_regie(text):
    return re.sub(r'\[[^\]]*\]', ' ', text)


def woerter(text):
    return len(re.findall(r'\w[\w’\'.-]*', ohne_regie(text)))


def sekunden(zeit):
    a, b = zeit.split('–')
    m = [int(x.split(':')[0]) * 60 + int(x.split(':')[1]) for x in (a, b)]
    return m[1] - m[0]


def regie_fett(text):
    return re.sub(r'(\[[^\]]*\])', r'**\1**', text)


def block(nr, key):
    d, k = DREHBUCH[key], KARTEN[key]
    weiter = k['weiter']
    gesprochen = sum(woerter(t) for t in d['text']) + woerter(weiter)
    sek = round(gesprochen / TEMPO * 60) + d.get('video', 0)
    video = f' + {d["video"]} s Video' if d.get('video') else ''
    out = [para(f'Folie {nr} · {d["titel"]}', b=True, sz=22, after=20, keep=True),
           para(f'Zeitfenster {k["zeit"]} ({sekunden(k["zeit"])} s) · Text: {gesprochen} Wörter, ca. '
                f'{sek} s{video and " mit Video"}', sz=17, after=60, keep=True)]
    for t in d['text']:
        out.append(para(T(regie_fett(t)), after=60, keep=True))
    if weiter:
        out.append(para(T(regie_fett('→ Überleitung zur nächsten Folie: ' + weiter)), after=60, keep=True))
    if d.get('freiwillig'):
        out.append(para('**Freiwillig, wenn Zeit bleibt:** ' + T(regie_fett(d['freiwillig'])), after=60, keep=True))
    out.append(para('**Das musst du wissen**', sz=18, after=20, keep=True))
    out.append(items([T(w) for w in d['wissen']], letters=False, sz=18, keep=True))
    out.append(para('', after=120))
    return out, gesprochen, sek


b = []
b.append(para('Der Stromkrieg – Drehbuch', b=True, sz=36, jc='center', after=60))
b.append(para('Was du pro Folie sagst und was du dazu wissen musst · Vortrag am 10. Dezember 2026', jc='center',
              after=200))
b.append(heading('So benutzt du das Drehbuch'))
b.append(items([
    'Lies den Text zwei-, dreimal laut, mit den Folien vor dir. Danach übst du nur noch mit den Karteikarten; der Text '
    'ist ein Vorschlag, sag ihn in eigenen Worten.',
    'Fast wörtlich lernen: Einstieg (Folie 1 und 2) und Schluss (Folie 13). Dazwischen reichen Kernsatz und Stichworte.',
    '**[Fett in Klammern]** ist Regie: **[Klick]** heisst klicken (Animation), die Überleitung sagst du beim Klick auf '
    'die nächste Folie. Alles ohne Klick erscheint von selbst.',
    f'Die Sprechzeit ist für ein ruhiges Tempo von {TEMPO} Wörtern pro Minute gerechnet. Mit Pausen, Klicks und '
    'Übergängen ergibt das die Zeitfenster der Karteikarten.',
    'Folie 6 gibt es zweimal: mit Video (Hauptfassung) und ohne Video (Fassung «…_ohne_Video»). Alles andere ist gleich.',
], letters=False))
b.append(para('', after=120))

summe_mit, summe_ohne = 0, 0
for nr, key in enumerate(HAUPTTEIL, 1):
    teile, w, s = block(nr, key)
    b += teile
    summe_mit += s
    summe_ohne += s if key not in ERSATZ.values() else 0
    for ersatz, ziel in ERSATZ.items():
        if ziel == key:
            teile, w, s2 = block(nr, ersatz)
            b += teile
            summe_ohne += s2

b.append(heading('Zeit insgesamt'))
b.append(para(f'Reine Sprechzeit nach Text (bei {TEMPO} Wörtern pro Minute, Videos eingerechnet): mit Video etwa '
              f'{summe_mit // 60}:{summe_mit % 60:02d} Minuten, ohne Video etwa {summe_ohne // 60}:{summe_ohne % 60:02d}. '
              'Pausen, Klicks und Übergänge bringen dich auf die geplanten 8:50; bis 10:00 bleibt gut eine Minute '
              'Reserve. Bist du beim Üben deutlich schneller, sprich langsamer und nimm die freiwilligen Sätze dazu.',
              after=0))

build(ZIEL, b, 'Der Stromkrieg – Drehbuch')
print('Sprechzeit mit Video', summe_mit, 's, ohne Video', summe_ohne, 's')
