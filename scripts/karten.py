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
    ], weiter='«Was Tesla dazu beitrug, zeigt ein kurzer Film.»'),
    'video': dict(folie='Video: Tesla – Gegen den Strom', zeit='2:55–3:45', punkte=[
        '«Teslas Drehfeldmotor von 1888 machte Wechselstrom auch für Fabriken brauchbar {kaick}. Was daraus '
        'wurde, zeigen 35 Sekunden Film.»',
        'Klick direkt auf das Video (nicht Leertaste): 0:00–0:35, es hält von selbst an; Internet nötig',
        'Danach: «Filme machen aus Tesla gern einen Helden. Was die Quellen sagen, sehen wir gleich.»',
        'Läuft es nicht: Link unter dem Video oder einfach weiter; die Zeit steckt in der Reserve',
    ], weiter='«Zurück zu den Fakten: Wie lief der Streit ab?»'),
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


def notiz(key, text):
    """Sprechernotiz für PowerPoint; text wandelt {schluessel} in Quellennummern um."""
    k = KARTEN[key]
    nr = (HAUPTTEIL + DISKUSSION).index(key) + 1
    zeilen = [f'KARTE {nr} · {k["zeit"]} · {k["folie"]}']
    zeilen += [f'• {p}' for p in k['punkte']]
    if k['weiter']:
        zeilen.append(f'→ {k["weiter"]}')
    return text('\n'.join(zeilen))
