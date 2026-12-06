"""Karteikarten für den freien Vortrag: wenige Stichpunkte pro Folie.

Eine Quelle steht als {schluessel} und wird zur Nummer wie im Handout.
Verwendet von praesentation_vorlage.py (Sprechernotizen) und karteikarten.py (Druckversion, A6).
"""

# Jede Karte: Folie, Zeitfenster, Stichpunkte, Überleitung (weiter). «Klick:» markiert, wann du klickst.
KARTEN = {
    'titel': dict(folie='Titelbild', zeit='0:00–0:25', punkte=[
        'Die Folie erscheint aus Schwarz. Warten, bis es ruhig ist',
        '«Wer kennt Nikola Tesla? Hand hoch.» – «Und wer kennt George Westinghouse?»',
        'Klick: Video (11 s, ohne Ton): Die Stadt wird dunkel, die Lichter gehen an, dann erscheint der Titel',
        '«New York 1889: Elektrisches Licht erobert die Stadt. Aber mit welchem Strom?»',
    ], weiter='Klick: «Darum geht es heute.»'),
    'these': dict(folie='Kernthese und Leitfrage', zeit='0:25–0:55', punkte=[
        'Morph: Das Bild schrumpft, die These erscheint',
        'Leitfrage vorlesen: Warum setzte sich Teslas Wechselstrom durch – und was zeigt das über den Aufstieg der USA?',
        'These in eigenen Worten: nicht der berühmtere Erfinder, sondern das billigere System mit dem stärkeren '
        'Geldgeber',
    ], weiter='«Warum ist das für die Weltmacht USA wichtig?»'),
    'erfinder': dict(folie='Erfinder und Geldgeber', zeit='1:30–2:05', punkte=[
        'Edison: Erfinder und Unternehmer, Glühlampe, Gleichstromnetz {jonnes}',
        'Tesla: aus Smiljan (heute Kroatien), 1884 sechs Monate bei Edison, dann getrennt {kaick}; 1931: zu viel '
        'Probieren, zu wenig Theorie {nyt31}',
        'Klick: Morgan finanziert Edison {jonnes}; Westinghouse kauft 1888 Teslas Patente {kaick}',
        'Westinghouse Electric baut mit Teslas Patenten die Netze (Schriftzug) {kaick}',
    ], weiter='«Was konnten die beiden Systeme?»'),
    'grafik': dict(folie='USA überholen Grossbritannien', zeit='0:55–1:30', punkte=[
        '1880: Grossbritannien 22,9 %, USA 14,7 % {bairoch}',
        '1913: USA 32 %, mehr als Grossbritannien und Deutschland zusammen',
        'Klick: Elektromotoren 5 % (1899), 78 % (1929) der Antriebsleistung {devine}',
        'Vorsicht: Zusammenhang, kein Beweis; auch Stahl, Bahn, Binnenmarkt',
    ], weiter='«Wer stand hinter den beiden Systemen?»'),
    'systeme': dict(folie='Sicherer gegen billiger', zeit='2:05–2:55', punkte=[
        'Gleichstrom: rund 110 V, gilt als sicher; aber ein Kraftwerk pro Quartier, viel Kupfer {pearl}',
        'Klick: Wechselstrom: Trafo hoch, 40 km, Trafo tief; wenig Verlust, auch Wasserkraft {jonnes,kaick}',
        'Edison 1889: nichts rechtfertige Hochspannung {edison89}; im Oktober 1889 stirbt John Feeks in den '
        'Leitungen über Manhattan {essig}',
        'Klick: Merksatz. Fair bleiben: Edisons Sorge war echt und passte zu seinem Geschäft',
    ], weiter='«Und was trug Tesla dazu bei?»'),
    'video': dict(folie='Video: Tesla – Gegen den Strom', zeit='2:55–3:45', punkte=[
        '«Teslas Drehfeldmotor von 1888 machte Wechselstrom auch für Fabriken brauchbar {kaick}. Was daraus '
        'wurde, zeigen 35 Sekunden Film.»',
        'Klick direkt auf das Video (nicht Leertaste): 0:00–0:35, es hält von selbst an; Internet nötig',
        'Danach: «Filme machen aus Tesla gern einen Helden. Was die Quellen sagen, sehen wir gleich.»',
        'Läuft es nicht: Link unter dem Video oder einfach weiter; die Zeit steckt in der Reserve',
    ], weiter='«Zurück zu den Fakten: Wie lief der Streit ab?»'),
    # Fassung ohne Video: ersetzt die Karte «video» (siehe ERSATZ)
    'motor': dict(folie='Teslas Motor (Fassung ohne Video)', zeit='2:55–3:45', punkte=[
        '«Teslas wichtigster Beitrag war nicht der Wechselstrom selbst, sondern ein Motor dafür.» {kaick}',
        'Drehfeld: zeitlich versetzte Wechselströme erzeugen ein drehendes Magnetfeld',
        'Motor: Das Feld nimmt den Läufer mit. Patente 1888; im Juli kauft sie Westinghouse {kaick}',
        'Fabrik: Wechselstrom treibt nun Maschinen an, nicht nur Lampen; 1929 liefern Elektromotoren 78 % '
        '(Folie 3) {devine}',
    ], weiter='«Wie lief der Streit ab?»'),
    'verlauf1': dict(folie='1882–1890', zeit='3:45–4:30', punkte=[
        '1882 Pearl Street: 85 Kunden, 400 Lampen {pearl}',
        '1884 Tesla bei Edison, nach sechs Monaten getrennt {kaick}',
        '1888 Westinghouse kauft Teslas Patente {kaick}; Brown tötet öffentlich Hunde {hughes58}',
        '1890 Auburn: William Kemmler, erste Hinrichtung; den Generator von Westinghouse hatte Brown gegen dessen '
        'Willen beschafft {essig,hughes58}',
    ], weiter='«Entschieden hat die Kampagne aber nichts.»'),
    'verlauf2': dict(folie='1891–1896 (der Zeitstrahl rollt weiter)', zeit='4:30–5:10', punkte=[
        '1891 Westinghouse in Geldnot; Tesla verzichtet auf Lizenzgebühren {carlson}',
        '1892 Edisons Firma und Thomson-Houston werden General Electric, mit Morgan {jonnes}',
        '1893 Weltausstellung Chicago mit Teslas System {kaick}',
        '1896 Niagara–Buffalo, rund 40 km {jonnes}',
    ], weiter='«Warum also Teslas System?»'),
    'warum': dict(folie='Kosten und Kapital', zeit='5:10–5:45', punkte=[
        'Kosten: wenige grosse Kraftwerke statt eines pro Quartier {jonnes}',
        'Kapital: Gilded Age, kaum Regeln; Bankiers wie Morgan («Robber Barons»); Westinghouse investiert '
        '{jonnes,kaick}',
        'Kampagne verpufft: ignorieren, bestreiten, mit Technik widerlegen {cole}',
    ], weiter='«Typisch amerikanisch? Ein Blick nach Europa.»'),
    'europa': dict(folie='Blick nach Europa', zeit='5:45–6:20', punkte=[
        '1891: Maschinenfabrik Oerlikon und AEG übertragen Drehstrom 175 km von Lauffen nach Frankfurt {steig}',
        'Fünf Jahre vor Niagara–Buffalo mit 40 km {jonnes}',
        'Klick: Transformator von Gaulard und Gibbs; Westinghouse kauft die US-Rechte {jonnes}',
        'Drehfeld: Galileo Ferraris in Turin, zur selben Zeit wie Tesla {carlson}',
    ], weiter='«Trotzdem erzählt man den Stromkrieg als Duell.»'),
    'mythen': dict(folie='Drei Mythen', zeit='6:20–7:10', punkte=[
        'Bild 1880: Edison gegen Brush; 1892 beide in GE {met,ech}',
        'Klick: Elefant: Versuche machte Brown; Topsy 1903 ohne Edison {hughes58,topsy}',
        'Klick: 50’000 Dollar: Tesla (1919) nennt «den Manager» {tesla19}',
        'Klick: Tesla allein: Trafo aus Europa, Ferraris zeitgleich {jonnes,carlson}',
        'Freiwillig: «Auch Tesla inszenierte sich: Das Blitz-Foto von 1899 ist eine Doppelbelichtung.» '
        'Vorab prüfen {carlson}',
    ], weiter='«Was bleibt bis heute?»'),
    'heute': dict(folie='Und heute', zeit='7:10–7:50', punkte=[
        'Steckdose: Wechselstrom; USA 120 V / 60 Hz, Schweiz 230 V / 50 Hz {iec}',
        'Gleichstrom kehrt zurück: Akkus, E-Autos, HGÜ seit 1954; SuedLink ab 2028 {gotland,bnetza}',
        'Tesla: Einheit, Autohersteller, Ladestecker-Norm {kaick,nacs}',
        'Pointe: Edisons Gleichstrom floss in Manhattan bis 2007 (Con Edison) {lee}',
    ], weiter='«Zurück zur Leitfrage.»'),
    'fazit': dict(folie='Fazit', zeit='7:50–8:50', punkte=[
        'Warum Teslas System gewann: billiger über weite Strecken; Edisons Sorge war echt, entschieden haben Kosten '
        'und Kapital',
        'Klick: Was das über die USA zeigt: billiger Strom und Grosskonzerne trugen den Aufstieg; Standards bleiben '
        'lange {david92}',
        'Schlusssatz: «Edison hatte den Namen, Tesla die Technik. Gewonnen hat das System mit dem Geld dahinter.»',
        'Kurze Pause, dann: «Danke – gibt es Fragen?» Bis hier rund 8:50, also gut 1 Minute Reserve',
    ], weiter=''),
    'frage1': dict(folie='Diskussion 1: Angst als Werbung', zeit='nur Fassung mit Diskussion', punkte=[
        'Nur, wenn Zeit bleibt; pro Frage zwei, drei Stimmen sammeln',
        'Beispiele: Werbung gegen die Konkurrenz, Wahlkampf',
        'Angst wirkt kurz; Nutzen und Kosten entscheiden {cole}',
    ], weiter=''),
    'frage2': dict(folie='Diskussion 2: Tesla als Kultfigur', zeit='nur Fassung mit Diskussion', punkte=[
        'Armes Genie gegen reichen Unternehmer: die Geschichte bleibt hängen',
        'Filme, Internet, Autohersteller machen den Namen bekannt {kaick}',
        'Quellen sind nüchterner, z. B. bei den 50’000 Dollar {tesla19}',
    ], weiter=''),
    'frage3': dict(folie='Diskussion 3: Standardkriege heute', zeit='nur Fassung mit Diskussion', punkte=[
        'VHS gegen Betamax, Blu-ray gegen HD DVD, Ladestecker {nacs}',
        'Oft gewinnt, wer Partner, tiefe Kosten und Kapital hat; Standards bleiben lange {david92}',
    ], weiter=''),
}

# Reihenfolge im Vortrag (Hauptteil, danach die Diskussion)
HAUPTTEIL = ['titel', 'these', 'grafik', 'erfinder', 'systeme', 'video', 'verlauf1', 'verlauf2', 'warum',
             'europa', 'mythen', 'heute', 'fazit']
DISKUSSION = ['frage1', 'frage2', 'frage3']  # nur in der Fassung mit Diskussion (Folie 14)
ERSATZ = {'motor': 'video'}  # Fassung ohne Video: Karte «motor» statt «video» (gleiche Nummer, gleiche Zeit)

# Aussprache der englischen Namen und Begriffe (Grossbuchstaben = betonte Silbe)
AUSSPRACHE = [
    ('Thomas Alva Edison', 'TOM-mes ÄL-we ÄD-di-ssn'),
    ('Nikola Tesla', 'NI-ko-la TES-la (serbisch, Betonung vorne)'),
    ('George Westinghouse', 'DSCHORDSCH WES-ting-haus'),
    ('J. P. Morgan', 'DSCHEI-PII MOR-gn'),
    ('Harold P. Brown', 'HÄ-rold PII BRAUN'),
    ('William Kemmler', 'WIL-jem KEM-ler'),
    ('Auburn', 'OO-börn'),
    ('Pearl Street', 'PÖRL STRIIT'),
    ('Manhattan', 'män-HÄT-tn'),
    ('Thomson-Houston', 'TOM-ssn HJUU-sstn'),
    ('General Electric', 'DSCHE-ne-rel i-LEK-trik'),
    ('Westinghouse Electric', 'WES-ting-haus i-LEK-trik'),
    ('Chicago', 'schi-KAA-go'),
    ('Niagara Falls', 'nai-ÄG-re FOOLS'),
    ('Buffalo', 'BAF-fe-lo'),
    ('Currier & Ives', 'KÖ-ri-er änd AIWS'),
    ('Charles Brush', 'TSCHAARLS BRASCH'),
    ('Harper’s Weekly', 'HAAR-pers WII-kli'),
    ('Gilded Age', 'GIL-did EIDSCH'),
    ('Robber Barons', 'ROB-ber BÄ-rens'),
    ('War of the Currents', 'WOOR ow dhe KA-rents'),
    ('Alternating Current', 'OL-ter-nei-ting KA-rent'),
    ('Direct Current', 'dai-REKT KA-rent'),
    ('Con Edison', 'KON ÄD-di-ssn'),
    ('Topsy', 'TOP-si'),
    ('Gaulard (franz.) und Gibbs', 'go-LAAR und GIBS'),
    ('Galileo Ferraris (ital.)', 'ga-li-LÄ-o fer-RAA-ris'),
    ('Smiljan (kroat.)', 'SMI-ljan'),
    ('Schenectady (falls erwähnt)', 'ske-NEK-te-di'),
]
TIPPS_AUSSPRACHE = [
    'th wie ein gelispeltes s (Zunge an die Zähne): «the», «Thomson»',
    'w mit runden Lippen wie ein kurzes u: «Westinghouse», «War»',
    'Namen in einem deutschen Vortrag ruhig deutsch betonen; wichtig ist, dass sie sicher klingen',
]

# Mögliche Fragen nach dem Vortrag mit kurzen Antworten (Playbook: alle; Übungsheft: die mit True)
FRAGEN = [
    (True, 'Was hat der Stromkrieg mit der Weltmacht USA zu tun?',
     'Er fällt genau in die Jahre, in denen die USA Grossbritannien als grösste Industriemacht überholten '
     '(Folie 3). Billiger Wechselstrom trieb die Fabriken an, und aus dem Streit wuchsen Weltkonzerne wie '
     'General Electric und Westinghouse, finanziert von Bankiers wie J. P. Morgan. Das ist typisch für das '
     'Gilded Age: wenig Staat, viel Kapital, harte Patentkämpfe. Aber: Strom war ein Grund unter mehreren, '
     'neben Stahl, Bahn und dem grossen Binnenmarkt.'),
    (True, 'War Wechselstrom nicht doch gefährlicher?',
     'Teilweise ja: Bei gleicher Spannung löst Wechselstrom mit 50 oder 60 Hz leichter Herzkammerflimmern aus '
     'als Gleichstrom. Gefährlich ist vor allem die hohe Spannung; darum wird sie vor dem Haus wieder '
     'heruntertransformiert. Edisons Sorge war also nicht erfunden, aber er übertrieb sie, weil es seinem '
     'Geschäft half.'),
    (True, 'War der Stromkrieg wirklich ein Duell Edison gegen Tesla?',
     'Es war der Kampf ihrer beiden Systeme: Edisons Gleichstrom gegen Teslas Wechselstrom. Geführt haben '
     'ihn aber vor allem die Firmen: Edison General Electric gegen Westinghouse, das mit Teslas Patenten '
     'arbeitete. Tesla lieferte die Erfindung, Westinghouse Fabriken, Netze und Geld.'),
    (True, 'Was genau hat Tesla erfunden?',
     'Ein Wechselstromsystem mit mehreren Phasen und dem Drehfeldmotor, 1888 patentiert. Damit konnten '
     'Motoren mit Wechselstrom laufen, also auch Fabriken. Den Wechselstrom selbst und den Transformator '
     'gab es schon; das Drehfeld fand Galileo Ferraris in Turin zur selben Zeit.'),
    (True, 'Hat Edison Tesla um 50’000 Dollar betrogen?',
     'Belegt ist das nicht. In Teslas eigenem Bericht von 1919 machte «der Manager» das Versprechen, nicht '
     'Edison. Sicher ist nur: Die beiden trennten sich nach sechs Monaten, und Edison wollte vom '
     'Wechselstrom nichts wissen.'),
    (True, 'War Edison der Bösewicht?',
     'Nein. Edison baute 1882 mit Pearl Street eines der ersten Stromnetze und hielt Hochspannung ehrlich für '
     'gefährlich; 1889 starben tatsächlich Menschen an Leitungen über New York. Er hielt aber auch an '
     'Gleichstrom fest, weil sein Geschäft daran hing, und sein Lager unterstützte Browns Tierversuche.'),
    (True, 'Wer hat den Stromkrieg gewonnen?',
     'Das System: Wechselstrom. Bei den Firmen Westinghouse und General Electric, die ab 1896 ihre Patente '
     'teilten. Edison verlor 1892 die Kontrolle über seine Firma, sein Name verschwand aus dem '
     'Firmennamen. Tesla verzichtete 1891 auf Lizenzgebühren und starb 1943 in Geldnot.'),
    (True, 'Warum kehrt Gleichstrom heute zurück?',
     'Heute kann Leistungselektronik auch Gleichstrom umspannen; das ging um 1890 nicht. Über sehr lange '
     'Strecken und in Seekabeln verliert Hochspannungs-Gleichstrom (HGÜ) weniger als Wechselstrom. Akkus, '
     'Solaranlagen und Elektronik arbeiten ohnehin mit Gleichstrom.'),
    (False, 'Warum stieg Edison nicht einfach auf Wechselstrom um?',
     'Er hatte Kraftwerke, Patente und Geräte für Gleichstrom gebaut, und er hielt Hochspannung ehrlich '
     'für gefährlich. Ein Wechsel hätte sein Geschäft entwertet. Seine Firma stieg trotzdem um: als '
     'General Electric, nach der Fusion von 1892.'),
    (False, 'Warum zeigst du ein Bild von Edison und Brush, wenn es um Edison und Tesla geht?',
     'Das Bild stammt von 1880, Jahre bevor Tesla nach New York kam. Es zeigt zweierlei: Edison hatte von '
     'Anfang an Rivalen, und schon damals stellte man den Wettbewerb als Duell zweier Erfinder dar. Am '
     'Ende landeten Brushs und Edisons Firma 1892 beide in General Electric. Entschieden haben also Firmen '
     'und Kapital, nicht ein Duell; dasselbe gilt für «Edison gegen Tesla».'),
    (False, 'Warum haben die USA 60 Hz und Europa 50 Hz?',
     'Nach gängiger Darstellung stellte Westinghouse um 1890 auf 60 Hz um, auch weil Teslas Motoren damit '
     'besser liefen; in Europa setzte die AEG nach Lauffen–Frankfurt 50 Hz durch. Die Einzelheiten sind in '
     'der Literatur nicht ganz sicher; heute sind beide Frequenzen technisch gleichwertig.'),
    (False, 'Wer war der bessere Erfinder?',
     'Das lässt sich nicht messen. Edison war ein Tüftler und Unternehmer mit grossem Labor, Tesla ein '
     'Theoretiker. Für weite Strecken hatte Tesla die bessere Technik; Edison hatte den Namen und das erste Netz in New York.'),
    (False, 'Warum haben die USA 120 Volt und wir 230 Volt?',
     'Die USA blieben bei der tiefen Spannung aus der Anfangszeit, die auf Edisons rund 110 Volt '
     'zurückgeht. In Europa setzte man später höhere Spannungen durch, weil dafür dünnere Kupferleitungen '
     'reichen.'),
    (False, 'Gab es den Stromkrieg auch in Europa?',
     'Weniger heftig. 1891 zeigte die Übertragung von Lauffen nach Frankfurt über 175 km, dass Drehstrom '
     'funktioniert, mit der Maschinenfabrik Oerlikon. Im selben Jahr gründete Charles E. L. Brown in Baden '
     'die BBC, die 1988 mit ASEA zu ABB wurde.'),
    (False, 'War das wirklich der erste Standardkrieg?',
     'Nein. Schon in den 1840er-Jahren stritten britische Bahngesellschaften um die Spurweite. Der '
     'Stromkrieg ist aber der prägende Standardkrieg der Elektrifizierung.'),
    (False, 'Warum zeigt die Grafik nur vier Jahre?',
     'Bairoch schätzt die Anteile nur für Stichjahre. Die Linien verbinden diese Punkte. Sicher ist '
     'deshalb nur: Die USA überholten Grossbritannien zwischen 1880 und 1900.'),
    (False, 'Woher weisst du, dass die Geschichte mit dem Elefanten falsch ist?',
     'Aus den Edison Papers der Rutgers University, einem Archiv mit Edisons Briefen und Akten. Es gibt '
     'keinen Beleg für Edisons Beteiligung; nur seine Filmfirma filmte die Tötung 1903.'),
    (False, 'Ist das Bild auf Folie 1 echt?',
     'Ja, ein Stich von William Allen Rogers für «Harper’s Weekly» von 1889. Nur Kamerafahrt, Abdunkeln '
     'und Aufleuchten im Video habe ich selbst gemacht.'),
    (False, 'Wem gehört die HGÜ-Technik von ASEA heute?',
     'ABB hat das Stromnetzgeschäft 2020 an Hitachi verkauft. Es heisst heute Hitachi Energy und sitzt in '
     'Zürich.'),
]


def notiz(key, text):
    """Sprechernotiz für PowerPoint; text wandelt {schluessel} in Quellennummern um."""
    k = KARTEN[key]
    nr = (HAUPTTEIL + DISKUSSION).index(ERSATZ.get(key, key)) + 1
    zeilen = [f'KARTE {nr} · {k["zeit"]} · {k["folie"]}']
    zeilen += [f'• {p}' for p in k['punkte']]
    if k['weiter']:
        zeilen.append(f'→ {k["weiter"]}')
    return text('\n'.join(zeilen))
