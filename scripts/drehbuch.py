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
        'Das Bild ist ein Stich von William Allen Rogers für «Harper’s Weekly», 1889. Kamerafahrt, Abdunkeln und '
        'Aufleuchten im Video sind eigene Bearbeitung (Bildnachweis auf der letzten Folie und im Handout).',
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
        'Mögliche Frage: «Morgan war doch reicher als Westinghouse?» Antwort: Ja. Aber Morgan setzte auf ein Geschäft, '
        'nicht auf Edison als Person: 1892 schmiedete er General Electric {morgan}, und bis 1896 setzte auch GE auf '
        'Wechselstrom {doe}. Ab da stand das grosse Kapital hinter Wechselstrom.',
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
        'trennten sie sich.',
        '[Klick] Entscheidend sind aber die Geldgeber: Hinter Edison stand der Bankier J. P. Morgan, hinter Tesla der '
        'Unternehmer George Westinghouse. Er kaufte 1888 Teslas Patente und baute damit die Netze.',
    ], wissen=[
        'Lebensdaten: Edison 1847–1931, Tesla 1856–1943, Westinghouse 1846–1914 (reich geworden mit der Druckluftbremse '
        'für Eisenbahnen), Morgan 1837–1913.',
        'Morgan gehörte zum Syndikat von Bankiers, das 1878 Edisons Elektrofirma (Edison Electric Light Company) '
        'gründete und ihm 30’000 Dollar für die Forschung gab {edisonEB}.',
        'Westinghouse kaufte die Patente im Juli 1888 {kaick}.',
    ]),
    'systeme': dict(titel='Gleichstrom war sicherer, Wechselstrom billiger', text=[
        'Edisons Gleichstrom hatte rund 110 Volt. Das galt als sicher. Aber der Strom kam nicht weit: Edison brauchte ein '
        'Kraftwerk pro Quartier und viel Kupfer.',
        '[Klick] Wechselstrom lässt sich mit dem Transformator hochsetzen, über weite Strecken schicken und vor der Stadt '
        'wieder heruntersetzen. Dann reichen wenige grosse Kraftwerke, auch Wasserkraft weit weg.',
        'Edison hielt dagegen: 1889 schrieb er, nichts rechtfertige Hochspannung. Allein Ende 1889 starben in New York '
        'mindestens fünf Menschen an Hochspannungsleitungen.',
        '[Klick] Der Merksatz: zehnfache Spannung, ein Zehntel des Stroms, ein Hundertstel des Verlusts. Fair bleiben: '
        'Edisons Sorge war echt – und sie passte zu seinem Geschäft.',
    ], wissen=[
        'Merksatz: Leistung P = U · I, Leitungsverlust P_V = I² · R. Gleiche Leistung, gleiche Leitung: 10-fache Spannung '
        '→ 1/10 des Stroms → 1/100 des Verlusts.',
        'Der Transformator braucht ein Magnetfeld, das sich ändert; das liefert nur Wechselstrom. Gleichstrom liess sich '
        'um 1890 nicht einfach und billig umspannen.',
        'Edisons Aufsatz erschien im November 1889 in der North American Review. Auf S. 630 steht: «There is no plea '
        'which will justify the use of high-tension and alternating currents … They are employed solely to reduce '
        'investment in copper wire and real estate» {edison89}. Der zweite Satz zeigt: Hochspannung spart Kupfer – '
        'genau Edisons Nachteil.',
        'Edisons Motive waren gemischt, teils eigennützig {edpCW}. Dazu kamen zwei Überzeugungen: Wechselstrom schade '
        'lebenden Zellen mehr als Gleichstrom, und Hochspannung gehöre nicht in Leitungen über öffentlichen Strassen. '
        'In den letzten vier Monaten von 1889 starben in New York mindestens fünf Menschen an Hochspannungsleitungen '
        '{edpCW}. Darum sagst du: «Seine Sorge war echt – und passte zu seinem Geschäft.»',
        'Mögliche Frage: «War Wechselstrom gefährlicher?» Teilweise ja: Bei gleicher Spannung löst Wechselstrom mit 50 '
        'oder 60 Hz leichter Herzkammerflimmern aus. Gefährlich ist vor allem die Hochspannung; darum wird sie vor dem '
        'Haus heruntertransformiert.',
    ]),
    'video': dict(titel='Vom Erfinder des Motors zur Kultfigur', video=35, text=[
        'Teslas Drehfeldmotor von 1888 brachte Wechselstrom in die Fabrik. Heute gilt Tesla als Erfinder von fast '
        'allem – so zeigt ihn ARTE in 35 Sekunden.',
        '[Klick direkt auf das Video, nicht auf die Leertaste. START 0:00, STOPP 0:35. Hält es nicht von selbst an: bei '
        '0:35 aufs Video klicken. Während des Films nicht reden.]',
        'Radio, Röntgen, Roboter, sogar David Bowie: So wurde Tesla zur Kultfigur. Was davon Mythos ist, zeige ich '
        'später.',
    ], wissen=[
        'Video: «Tesla: Gegen den Strom» von ARTE, YouTube, youtu.be/nQBeuDoOgL8 {video}. Der Einstieg (0:00–0:35) '
        'zählt Teslas Erfindungen auf (Robotik, Neonlicht, Radio, Röntgenstrahlen, Wechselstrom), dazu die Einheit, '
        'die Automarke und David Bowie, der Tesla im Film spielte. Dann fragt der Film: Wie wurde ein Wissenschaftler '
        'zur Inspiration für so viele Künstler?',
        'Das Video behandelt den Stromkrieg nicht, sondern Teslas Wirkung auf Kunst und Popkultur. Darum sagst du die '
        'Fakten selbst und zeigst den Einstieg als Beispiel für das Bild, das Folie 11 prüft.',
        'Später im Video: das Foto von 1899 als Fotomontage, Teslas Absturz in die Armut, Tesla als Vorlage für den '
        'verrückten Wissenschaftler in Superman (1941) und die nie aufgeführte Oper «Looking for Tesla».',
        'Technik: Das Video braucht Internet. Vor dem Vortrag im Raum testen: startet es bei 0:00? Kommt Werbung? Hält '
        'es bei 0:35 an? Geht etwas nicht: Video weglassen, nur den ersten Satz sagen und weiterklicken.',
        'Teslas System: mehrere Phasen und der Drehfeldmotor (Induktionsmotor). Heute ist Drehstrom mit drei Phasen im '
        'Netz Standard.',
    ]),
    'verlauf1': dict(titel='1882–1890: Aus Edisons Mitarbeiter wurde ein Rivale', text=[
        '1882 eröffnete Edison in New York sein Kraftwerk an der Pearl Street: Gleichstrom für knapp 90 Kunden und rund 400 Lampen.',
        '1884 kam Tesla zu Edison; nach sechs Monaten trennten sie sich.',
        '1888 kaufte Westinghouse Teslas Patente. Im selben Jahr startete Edisons Lager eine Kampagne: Der Ingenieur '
        'Harold Brown tötete öffentlich Hunde mit Wechselstrom, um zu zeigen, wie gefährlich er sei.',
        '1890 folgte in Auburn die erste Hinrichtung auf dem elektrischen Stuhl – ausgerechnet mit einem Generator von '
        'Westinghouse. Die Botschaft: Wechselstrom tötet.',
    ], wissen=[
        'Brown führte 1888 in New York öffentlich Tierversuche vor; Versuche mit Tieren liefen auch in Edisons Labor in '
        '(West) Orange {edpCW}.',
        'Den Westinghouse-Generator für den Stuhl beschafften Edisons Verbündete, nicht Edison selbst {edpCW}.',
        'Edison und seine Firma nannten Wechselstrom den «executioner’s current», den Strom des Henkers, und '
        'verlangten mehr Aufsicht über die Stromfirmen {edpCW}.',
        'Die erste Hinrichtung: William Kemmler, 1890 im Gefängnis Auburn im Staat New York {edpCW}.',
        'Edison selbst hielt sich im Hintergrund, aber sein Labor half Brown. Sag also nicht, Edison habe nichts damit '
        'zu tun gehabt.',
    ]),
    'verlauf2': dict(titel='1891–1896: Teslas Wechselstrom setzte sich durch', text=[
        '[Der Zeitstrahl rollt von selbst weiter.]',
        '1891 übertrug in Europa die Maschinenfabrik Oerlikon Strom über 175 Kilometer – dazu gleich mehr.',
        '1892 ging Edisons Firma in General Electric auf, eingefädelt vom Bankier J. P. Morgan. Edisons Name '
        'verschwand.',
        '1893 gewann Westinghouse die Weltausstellung in Chicago: 399’000 Dollar mit Wechselstrom, gegen 554’000 mit '
        'Gleichstrom.',
        '1896 leuchtete Buffalo mit Strom von den Niagarafällen – und auch General Electric setzte nun auf Wechselstrom.',
    ], wissen=[
        'Lauffen–Frankfurt 1891: Übertragung über 175 km zur Elektrotechnischen Ausstellung in Frankfurt, laut HLS der '
        'Durchbruch der Wechselstromtechnik {steig}. Folie 10 kommt darauf zurück.',
        'General Electric 1892: Fusion von Edison General Electric und Thomson-Houston {edpCW}, eingefädelt von '
        'J. P. Morgan {morgan}.',
        'Chicago 1893: General Electric bot 554’000 Dollar für Gleichstrom, Westinghouse 399’000 für Wechselstrom, also '
        'fast 30 % weniger. Im selben Jahr bekam Westinghouse auch den Auftrag für die Niagarafälle {doe}.',
        'Buffalo: Am 16. November 1896 leuchtete Buffalo mit Wechselstrom von den Niagarafällen; bis dahin war auch GE '
        'auf Wechselstrom umgestiegen {doe}.',
    ]),
    'warum': dict(titel='Kosten und Kapital entschieden – die Kampagne verpuffte', text=[
        'Drei Gründe. [Die Felder erscheinen von selbst.]',
        'Erstens die Kosten: hohe Spannung, wenig Verlust, also wenige grosse Kraftwerke statt eines pro Quartier. In '
        'Chicago war Wechselstrom fast 30 Prozent billiger.',
        'Zweitens das Kapital: Im Gilded Age regelte der Staat kaum etwas. Westinghouse investierte, und der Bankier '
        'Morgan schmiedete 1892 General Electric.',
        'Drittens verpuffte die Kampagne: Tierversuche und elektrischer Stuhl machten Angst, aber Wechselstrom setzte '
        'sich trotzdem durch. Bis 1896 stieg sogar Edisons frühere Firma um.',
    ], wissen=[
        'Gilded Age («vergoldetes Zeitalter», etwa 1870–1900), benannt nach einem Roman von Mark Twain: an der '
        'Oberfläche Wachstum und Reichtum, darunter Korruption und Ungleichheit. Robber Barons («Raubritter») ist ein '
        'abschätziger Name für mächtige Unternehmer und Bankiers.',
        'Morgan schmiedete auch andere Grosskonzerne, etwa US Steel und International Harvester {morgan}: typisch für '
        'das Gilded Age.',
        'Edison war nicht blind für die Vorteile von Wechselstrom: Er verbesserte sein System und versuchte eigene '
        'Wechselstrom-Bauteile, aber zu wenig und zu spät, um Westinghouse einzuholen {edpCW}.',
        'Mögliche Frage: «Hat die Kampagne gar nichts bewirkt?» Sie machte Schlagzeilen und brachte den elektrischen '
        'Stuhl {edpCW}, aber Städte und Firmen kauften trotzdem Wechselstrom, weil er billiger war {doe}.',
    ]),
    'europa': dict(titel='Wechselstrom war keine rein amerikanische Erfindung', text=[
        '1891 übertrug die Maschinenfabrik Oerlikon Strom über 175 Kilometer zur Elektrotechnischen Ausstellung in '
        'Frankfurt, von Lauffen am Neckar aus. Zum Vergleich: Edisons Kraftwerk an der Pearl Street versorgte ein '
        'Quartier.',
        '[Klick] Das war der Durchbruch der Wechselstromtechnik – in Europa. Der Ingenieur dahinter, Charles E. L. '
        'Brown, gründete im selben Jahr in Baden die BBC, die heutige ABB.',
    ], wissen=[
        'Charles E. L. Brown (1863–1924) aus Winterthur leitete die Elektroabteilung der Maschinenfabrik Oerlikon; 1891 '
        'gründete er mit Walter Boveri die BBC in Baden, heute ABB {steig}.',
        'Fünf Jahre vor Niagara–Buffalo (1896) lief in Europa schon eine Übertragung über 175 km. Das brauchst du auf '
        'Folie 11 für den dritten Mythos.',
        'Auf deutscher Seite war die AEG beteiligt. Das steht nicht in deiner Quelle; nenne die AEG nur, wenn jemand '
        'fragt.',
    ]),
    'mythen': dict(titel='Mythen machen den Stromkrieg zum Duell', text=[
        'Schon dieses Bild von 1880 zeigt Edison im Zweikampf, aber mit Charles Brush, einem Pionier der Bogenlampe – '
        'Jahre bevor Tesla nach New York kam.',
        '[Klick] Mythos eins: Edison habe einen Elefanten getötet. Die Tierversuche machte Brown, und die Elefantenkuh '
        'Topsy starb erst 1903, ohne Edison.',
        '[Klick] Mythos zwei: Edison habe Tesla um 50’000 Dollar geprellt. In Teslas eigenem Bericht von 1919 machte '
        '«der Manager» das Versprechen, nicht Edison.',
        '[Klick] Mythos drei: Tesla habe den Wechselstrom allein erfunden. Sein Beitrag war das System mit dem '
        'Drehfeldmotor; den Durchbruch der Wechselstromtechnik schafften 1891 auch Ingenieure in Europa.',
    ], freiwillig='Auch Tesla inszenierte sich: Das berühmte Blitz-Foto von 1899 ist eine Fotomontage – das zeigt '
                  'sogar das Video von vorhin.',
        wissen=[
        'Die Karikatur ist «The Electric Light» von Currier & Ives, 1880, im Metropolitan Museum of Art (Bildnachweis).',
        'Topsy wurde 1903 im Luna Park auf Coney Island getötet; Edisons Filmfirma filmte, Edison selbst war nicht '
        'beteiligt {topsy}.',
        'Wie hartnäckig der Mythos ist: Sogar die Seite des US-Energieministeriums schreibt, Edison habe öffentlich Tiere '
        'getötet {doe}.',
        'Teslas Satz von 1919: «The Manager had promised me fifty thousand dollars on the completion of this task but it '
        'turned out to be a practical joke» {tesla19}, S. 63. Danach kündigte er. Edisons Satz vom «amerikanischen '
        'Humor» stammt aus späteren Erzählungen.',
        'Das Blitz-Foto: Tesla sitzt 1899 in seinem Labor in Colorado Springs, während künstliche Blitze durch den Raum '
        'schlagen. Das Video {video} entlarvt es im dritten Teil als bewusste Inszenierung und Fotomontage, die Tesla '
        'zum modernen Prometheus machte.',
    ]),
    'heute': dict(titel='Wechselstrom prägt die Steckdose, Gleichstrom kehrt zurück', text=[
        'Aus jeder Steckdose kommt Wechselstrom: in den USA 120 Volt und 60 Hertz, bei uns 230 Volt und 50 Hertz.',
        'Gleichzeitig kehrt Gleichstrom zurück: Computer, LED-Lampen, Solarzellen und Elektroautos arbeiten damit, und '
        'für sehr lange Leitungen nutzt man Hochspannungs-Gleichstrom.',
        'Tesla ist heute eine Einheit und ein Autohersteller.',
        'Und die Pointe: Edisons Gleichstrom floss in Manhattan noch bis 2007.',
    ], wissen=[
        'Warum Gleichstrom zurückkehrt: Leistungselektronik kann ihn heute umspannen, und über sehr lange Strecken und in '
        'Seekabeln verliert Hochspannungs-Gleichstrom (HGÜ) weniger. Die Beispiele Computer, LED, Solarzellen, '
        'Elektroautos und HGÜ nennt das US-Energieministerium {doe}.',
        'Die Einheit Tesla (T) für die magnetische Flussdichte gibt es seit 1960, den Autohersteller seit 2003 {kaick}.',
        'Con Edison schaltete den letzten Gleichstromanschluss am 14. November 2007 ab, 125 Jahre nach Pearl Street '
        '{lee}.',
        'Mögliche Frage: «Warum 60 Hz in den USA und 50 Hz bei uns?» Die Herkunft ist nicht ganz sicher. Sag nur: Früh '
        'gewählte Standards bleiben, weil alles darauf gebaut ist.',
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
        'Pfadabhängigkeit: Ein früher Standard bleibt, weil alles darauf gebaut ist, etwa 120 V und 60 Hz.',
        'Wer gewonnen hat: das System Wechselstrom und die Firmen Westinghouse und General Electric. Edison schied 1892 '
        'aus dem Elektrogeschäft aus {edpCW}; Tesla starb 1943 in Geldnot {kaick}.',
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


def main():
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
        'Folie 6 zeigt das Video «Tesla: Gegen den Strom»: START 0:00, STOPP 0:35. Startet es nicht oder kommt Werbung, '
        'lässt du es weg und sagst nur den ersten Satz.',
    ], letters=False))
    b.append(para('', after=120))

    summe = 0
    for nr, key in enumerate(HAUPTTEIL, 1):
        teile, w, sek = block(nr, key)
        b += teile
        summe += sek

    b.append(heading('Zeit insgesamt'))
    b.append(para(f'Reine Sprechzeit nach Text (bei {TEMPO} Wörtern pro Minute, beide Videos eingerechnet): etwa '
                  f'{summe // 60}:{summe % 60:02d} Minuten. Pausen, Klicks und Übergänge bringen dich auf die geplanten '
                  '8:50; bis 10:00 bleibt gut eine Minute Reserve. Bist du beim Üben deutlich schneller, sprich langsamer '
                  'und nimm die freiwilligen Sätze dazu.', after=0))

    build(ZIEL, b, 'Der Stromkrieg – Drehbuch')
    print('Sprechzeit mit Video', summe, 's')


if __name__ == '__main__':
    main()
