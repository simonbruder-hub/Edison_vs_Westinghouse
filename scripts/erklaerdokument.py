"""Erklärdokument zur Präsentation: pro Folie das Bild, was zu sehen ist, was du sagst und Antworten auf Fragen.

Aufruf: python3 scripts/erklaerdokument.py   → vorbereitung/Erklaerdokument_Stromkrieg.docx
Braucht das PDF der Folien (abgabe/Praesentation_Stromkrieg_Bruder.pdf, aus bauen.sh) und pdftoppm.
Der Sprechtext kommt aus drehbuch.py, Zeitfenster und Überleitungen aus karten.py.
"""
import shutil
import subprocess
import tempfile
from pathlib import Path

from drehbuch import DREHBUCH, regie_fett
from fhnw_docx import PB, ROOT, build, heading, image, items, para, references, table
from karten import HAUPTTEIL, KARTEN
from quellen import gemeinsame_zitate

Z = gemeinsame_zitate()
T = Z.text
FOLIEN_PDF = ROOT / 'abgabe' / 'Praesentation_Stromkrieg_Bruder.pdf'
ZIEL = ROOT / 'vorbereitung' / 'Erklaerdokument_Stromkrieg.docx'

# Pro Folie: was zu sehen ist (mit Klicks), Klicks für die Übersicht und Fragen mit Antworten
ERKLAERUNG = {
    'titel': dict(klicks='1 (Video)', sieht=[
        'Über den ganzen Bildschirm: ein Stich von William Allen Rogers für «Harper’s Weekly», 1889 – eine Strasse in '
        'New York bei Nacht mit elektrischen Lampen und Leitungen.',
        'Erster Klick: Ein Video von 11 Sekunden ohne Ton läuft. Die Kamera fährt heran, die Stadt wird dunkel, die '
        'Lampen gehen nacheinander an; am Schluss erscheint der Titel mit deinem Namen, dem Modul und dem Datum.',
        'Unten rechts der Bildnachweis.',
    ], fragen=[
        ('Ist das Bild echt?', 'Ja, ein Stich von William Allen Rogers für «Harper’s Weekly» von 1889. Nur Kamerafahrt, '
         'Abdunkeln und Aufleuchten im Video habe ich selbst gemacht.'),
        ('Warum steht Westinghouse im Untertitel?', 'Weil der eigentliche Gegner von Edisons Firma die Firma von George '
         'Westinghouse war. Tesla lieferte die Patente, Westinghouse kaufte sie und baute die Netze {kaick}.'),
    ]),
    'these': dict(klicks='–', sieht=[
        'Morph: Das Titelbild schrumpft und wandert links in einen Rahmen.',
        'Oben die These als Überschrift: «Nicht der berühmtere Erfinder gewann, sondern das billigere System».',
        'Rechts die Leitfrage: «Warum setzte sich Teslas Wechselstrom gegen Edisons Gleichstrom durch – und was zeigt '
        'das über den Aufstieg der USA?»',
    ], fragen=[
        ('Morgan war doch reicher als Westinghouse – passt die These?', 'Ja. Morgan setzte auf ein Geschäft, nicht auf '
         'Edison als Person: 1892 schmiedete er General Electric {morgan}, und bis 1896 setzte auch GE auf Wechselstrom '
         '{doe}. Ab da stand das grosse Kapital hinter Wechselstrom.'),
        ('Hat Tesla den Wechselstrom erfunden?', 'Nein. Er erfand ein System mit mehreren Phasen und dem Drehfeldmotor, '
         '1888 patentiert {kaick}. Den Wechselstrom selbst gab es schon; mehr dazu auf Folie 11.'),
    ]),
    'grafik': dict(klicks='1', sieht=[
        'Liniengrafik: Anteil an der Industrieproduktion der Welt in Prozent, Stichjahre 1860 bis 1913, für die USA, '
        'Grossbritannien und Deutschland. Grau hinterlegt sind die Jahre des Stromkriegs. Zwischen 1880 und 1900 '
        'kreuzen sich die Linien der USA und Grossbritanniens; 1913 stehen die USA bei 32 %.',
        'Per Klick rechts die Kennzahl «5 % → 78 %»: Anteil der Elektromotoren an der Antriebsleistung der '
        'US-Industrie, 1899 und 1929.',
        'Unter der Grafik die Quelle: eigene Darstellung nach Bairoch.',
    ], fragen=[
        ('Warum zeigt die Grafik nur vier Jahre?', 'Bairoch schätzt die Anteile nur für Stichjahre {bairoch}. Die '
         'Linien verbinden diese Punkte; sicher ist nur, dass die USA Grossbritannien zwischen 1880 und 1900 '
         'überholten.'),
        ('Was heisst «Antriebsleistung»?', 'Die Leistung aller Maschinenantriebe in den Fabriken, in PS. Um 1900 '
         'trieben meist Dampfmaschinen über Wellen und Riemen die Maschinen an, 1929 meist Elektromotoren {devine}.'),
        ('Hat der Strom die USA zur Weltmacht gemacht?', 'Nicht allein. Strom war ein Grund unter mehreren, neben '
         'Stahl, Bahn und dem grossen Binnenmarkt. Die Grafik zeigt einen Zusammenhang, keinen Beweis.'),
    ]),
    'erfinder': dict(klicks='1', sieht=[
        'Oben die Erfinder mit Foto: links Thomas A. Edison, rechts Nikola Tesla, je mit einer Zeile.',
        'Per Klick darunter die Geldgeber: J. P. Morgan (M) unter Edison, George Westinghouse (W) unter Tesla, '
        'verbunden mit feinen Linien; dazu der Schriftzug der Westinghouse Electric Company.',
    ], fragen=[
        ('Wie finanzierte Morgan Edison?', 'Ein Syndikat von Bankiers, darunter Morgan und die Vanderbilts, gründete '
         '1878 die Edison Electric Light Company und gab Edison 30’000 Dollar für die Forschung {edisonEB}.'),
        ('Wer war George Westinghouse?', 'Ein Unternehmer aus Pittsburgh, reich geworden mit der Druckluftbremse für '
         'Eisenbahnen. Er kaufte im Juli 1888 Teslas Patente und baute damit die Wechselstromnetze {kaick}.'),
        ('Warum trennten sich Edison und Tesla?', 'Tesla schreibt 1919, «der Manager» habe ihm 50’000 Dollar '
         'versprochen und es dann als Scherz abgetan {tesla19}. Dazu kam: Edison wollte vom Wechselstrom nichts '
         'wissen.'),
    ]),
    'systeme': dict(klicks='2', sieht=[
        'Schaubild in zwei Bahnen; die Porträts wandern per Morph von Folie 4 an den Anfang der Bahnen.',
        'Oben Gleichstrom (Edison): Kraftwerk → ein Quartier, rund 110 V. Darunter «+ niedrige Spannung, gilt als '
        'sicher» und «– ein Kraftwerk pro Quartier».',
        'Erster Klick: unten Wechselstrom (Tesla und Westinghouse): Kraftwerk → Trafo hoch → Hochspannung über weite '
        'Strecken → Trafo tief → Stadt. Darunter «+ wenig Verlust, grosse Kraftwerke» und «– Hochspannung tödlich '
        '(1889)».',
        'Zweiter Klick: der Merksatz «10-fache Spannung → 1/10 des Stroms → 1/100 des Verlusts (P = I² · R)».',
    ], fragen=[
        ('Warum geht der Transformator nur mit Wechselstrom?', 'Ein Transformator braucht ein Magnetfeld, das sich '
         'ständig ändert, und das liefert nur Wechselstrom. Gleichstrom liess sich um 1890 nicht einfach umspannen; '
         'heute geht das mit Leistungselektronik.'),
        ('Was heisst der Merksatz genau?', 'Für dieselbe Leistung (P = U · I) braucht man bei 10-facher Spannung nur '
         '1/10 des Stroms. Der Verlust in der Leitung ist I² · R, also nur noch 1/100.'),
        ('War Wechselstrom gefährlicher?', 'Teilweise ja: Bei gleicher Spannung löst Wechselstrom leichter '
         'Herzkammerflimmern aus. Gefährlich ist vor allem die Hochspannung; darum wird sie vor dem Haus wieder '
         'heruntertransformiert.'),
        ('War Edisons Sorge nur vorgeschoben?', 'Nein. Die Edison Papers nennen seine Motive gemischt: teils '
         'eigennützig, teils echte Überzeugung, dass Hochspannung nicht in Leitungen über öffentlichen Strassen gehört '
         '{edpCW}. 1889 schrieb er, nichts rechtfertige Hochspannung und Wechselstrom {edison89}.'),
    ]),
    'video': dict(klicks='Video anklicken', sieht=[
        'Vorschaubild des YouTube-Videos «Tesla: Gegen den Strom» mit Play-Knopf; darunter die Quellenzeile mit '
        '«abspielen 0:00 bis 0:35» und dem Link.',
        'Klick direkt auf das Video, nicht auf die Leertaste: START 0:00. Bei 0:35 hält es an; sonst nochmals aufs '
        'Video klicken (STOPP 0:35).',
        'Ohne Internet bleibt nur das Vorschaubild stehen: dann das Video weglassen.',
    ], fragen=[
        ('Warum zeigst du dieses Video?', 'Als Beispiel dafür, wie Filme Tesla als Helden erzählen. Die Fakten habe ich '
         'vorher selbst gesagt; der Film ist kein Beleg, er führt zu den Mythen auf Folie 11.'),
        ('Was ist ein Drehfeldmotor?', 'Mehrere zeitlich versetzte Wechselströme erzeugen ein Magnetfeld, das sich '
         'dreht; es nimmt den drehenden Teil des Motors mit. So konnten Fabriken Maschinen mit Wechselstrom antreiben '
         '{kaick}.'),
    ]),
    'verlauf1': dict(klicks='–', sieht=[
        'Zeitstrahl mit vier Stationen, die nacheinander erscheinen: 1882 Pearl Street, 1884 Tesla bei Edison, 1888 '
        'Teslas Patente, 1890 Elektrischer Stuhl.',
        'Über 1890 ein kleines Bild der ersten Hinrichtung auf dem elektrischen Stuhl (kolorierte Illustration).',
    ], fragen=[
        ('Wer war Harold P. Brown?', 'Ein Elektroingenieur, der 1888 in New York öffentlich Hunde mit Wechselstrom '
         'tötete, um ihn als gefährlich darzustellen. Versuche mit Tieren liefen auch in Edisons Labor {edpCW}.'),
        ('Warum ausgerechnet ein Generator von Westinghouse?', 'Edisons Verbündete beschafften ihn, damit man den Tod '
         'mit Westinghouse und Wechselstrom verband; Edison selbst beschaffte ihn nicht {edpCW}.'),
        ('Wer war William Kemmler?', 'Ein verurteilter Mörder. Er wurde 1890 im Gefängnis Auburn im Staat New York als '
         'erster Mensch auf dem elektrischen Stuhl hingerichtet {edpCW}.'),
    ]),
    'verlauf2': dict(klicks='–', sieht=[
        'Morph: Der Zeitstrahl rollt nach links weiter.',
        'Vier neue Stationen: 1891 Lauffen–Frankfurt (175 km), 1892 General Electric (mit Morgan), 1893 Chicago '
        '(399’000 statt 554’000 Dollar), 1896 Niagara–Buffalo.',
    ], fragen=[
        ('Wie konnte Westinghouse in Chicago so viel billiger sein?', 'Mit Wechselstrom und Transformatoren reichen '
         'wenige grosse Kraftwerke und dünnere Kupferleitungen. Westinghouse verlangte 399’000 Dollar, General '
         'Electric für Gleichstrom 554’000 {doe}: Wechselstrom war fast 30 % billiger.'),
        ('Wann war der Stromkrieg vorbei?', 'Spätestens mit Niagara: Am 16. November 1896 leuchtete Buffalo mit Strom '
         'von den Niagarafällen, und auch General Electric setzte inzwischen auf Wechselstrom {doe}.'),
        ('Was wurde aus Edison?', '1892 ging seine Firma in General Electric auf, und er verliess das Elektrogeschäft '
         '{edpCW}. Danach arbeitete er an anderen Erfindungen weiter.'),
    ]),
    'warum': dict(klicks='–', sieht=[
        'Drei Spalten, die nacheinander erscheinen: 1 Kosten, 2 Kapital, 3 Kampagne, je mit einem Satz und den '
        'Quellen.',
    ], fragen=[
        ('Was war das Gilded Age?', '«Vergoldetes Zeitalter», etwa 1870 bis 1900, benannt nach einem Roman von Mark '
         'Twain: an der Oberfläche Wachstum und Reichtum, darunter Korruption und Ungleichheit. Der Staat regelte die '
         'Wirtschaft kaum.'),
        ('Wer waren die Robber Barons?', '«Raubritter»: ein abschätziger Name für mächtige Unternehmer und Bankiers. '
         'Morgan schmiedete nicht nur General Electric, sondern auch US Steel und International Harvester {morgan}.'),
        ('Hat die Kampagne gar nichts bewirkt?', 'Sie machte Schlagzeilen und brachte den elektrischen Stuhl {edpCW}. '
         'Aber Städte und Firmen kauften trotzdem Wechselstrom, weil er billiger war {doe}.'),
    ]),
    'europa': dict(klicks='1', sieht=[
        'Zwei Balken für die Länge der Leitung: 1882 Pearl Street (ein Quartier, fast kein Balken) und 1891 '
        'Lauffen–Frankfurt (175 km, langer Balken).',
        'Per Klick unten zwei Sätze: Die Übertragung nach Frankfurt war der Durchbruch der Wechselstromtechnik; ihr '
        'Ingenieur Charles E. L. Brown gründete im selben Jahr in Baden die BBC, die heutige ABB.',
    ], fragen=[
        ('Was hat das mit der Schweiz zu tun?', 'Charles E. L. Brown aus Winterthur leitete die Elektroabteilung der '
         'Maschinenfabrik Oerlikon. 1891 gründete er mit Walter Boveri in Baden die BBC, heute ABB {steig}.'),
        ('Gab es auch in Europa einen Stromkrieg?', 'Weniger heftig. Lauffen–Frankfurt zeigte 1891, dass Wechselstrom '
         'über weite Strecken funktioniert {steig}, fünf Jahre bevor Strom von den Niagarafällen nach Buffalo floss '
         '{doe}.'),
        ('War nicht auch die AEG beteiligt?', 'Ja, auf deutscher Seite. Meine Quelle, das Historische Lexikon der '
         'Schweiz, nennt nur Oerlikon; darum habe ich nur Oerlikon erwähnt.'),
        ('Warum 50 Hz bei uns und 60 Hz in den USA?', 'Die Herkunft ist in der Literatur nicht ganz sicher. Sicher ist: '
         'Früh gewählte Standards bleiben, weil alles darauf gebaut ist.'),
    ]),
    'mythen': dict(klicks='3', sieht=[
        'Links die Karikatur «The Electric Light» von 1880: Edison (links) ringt mit Charles Brush, dem Pionier der '
        'Bogenlampe; darunter die Legende und der Bildnachweis.',
        'Rechts drei Kästen mit Mythos und Befund, per Klick nacheinander: Elefant, 50’000 Dollar, Tesla allein.',
    ], fragen=[
        ('Woher kommt die Elefanten-Geschichte?', 'Die Elefantenkuh Topsy wurde 1903 im Luna Park auf Coney Island '
         'getötet. Der Film darüber trägt Edisons Namen, aber Edison war nicht beteiligt {topsy}. Selbst die Seite des '
         'US-Energieministeriums schreibt, Edison habe öffentlich Tiere getötet {doe}: So hartnäckig ist der Mythos.'),
        ('Hat Edison Tesla um 50’000 Dollar betrogen?', 'Belegt ist das nicht. In Teslas eigenem Bericht von 1919 machte '
         '«der Manager» das Versprechen, nicht Edison {tesla19}.'),
        ('Warum zeigst du ein Bild mit Brush?', 'Es stammt von 1880, Jahre bevor Tesla nach New York kam. Schon damals '
         'stellte man den Wettbewerb als Duell zweier Erfinder dar.'),
        ('Ist Teslas Blitz-Foto echt? (nur, wenn du es erwähnt hast)', 'Es ist eine Doppelbelichtung: Blitze und Tesla '
         'wurden getrennt aufgenommen {video}.'),
    ]),
    'heute': dict(klicks='–', sieht=[
        'Vier Felder mit Kürzeln, die nacheinander erscheinen: AC Steckdose, DC Gleichstrom zurück, T Tesla als Name, '
        'NY Edison bis 2007.',
    ], fragen=[
        ('Warum kehrt Gleichstrom zurück?', 'Computer, LED-Lampen, Solarzellen und Elektroautos arbeiten mit '
         'Gleichstrom, und für sehr lange Leitungen nutzt man Hochspannungs-Gleichstrom {doe}. Leistungselektronik kann '
         'ihn heute umspannen.'),
        ('Seit wann ist «Tesla» eine Einheit?', 'Seit 1960: Tesla (T) ist die Einheit der magnetischen Flussdichte '
         '{kaick}.'),
        ('Floss in Manhattan wirklich bis 2007 Gleichstrom?', 'Ja. Con Edison schaltete den letzten '
         'Gleichstromanschluss am 14. November 2007 ab, 125 Jahre nach Pearl Street {lee}.'),
        ('Warum 120 Volt in den USA und 230 Volt bei uns?', 'Die USA blieben bei der tiefen Spannung der Anfangszeit, '
         'die auf Edisons rund 110 Volt zurückgeht. In Europa setzte man später höhere Spannungen durch, weil dafür '
         'dünnere Kupferleitungen reichen.'),
    ]),
    'fazit': dict(klicks='1', sieht=[
        'Wieder die nächtliche Stadt, abgedunkelt; der Übergang führt durch Schwarz.',
        'Links «Warum Teslas System gewann»; per Klick rechts «Was das über die USA zeigt». Unten «Danke – Fragen?».',
    ], fragen=[
        ('Wer hat den Stromkrieg gewonnen?', 'Das System Wechselstrom und die Firmen Westinghouse und General Electric. '
         'Edison schied 1892 aus dem Elektrogeschäft aus {edpCW}; Tesla starb 1943 in Geldnot {kaick}.'),
        ('Was zeigt das über die Weltmacht USA?', 'Billiger Strom trieb die Fabriken an {devine}, und Grosskonzerne wie '
         'General Electric, geschmiedet von Bankiers wie Morgan {morgan}, prägten die Wirtschaft. In diesen Jahren '
         'überholten die USA Grossbritannien als grösste Industriemacht {bairoch}.'),
        ('Was ist Pfadabhängigkeit?', 'Ein früher Standard bleibt, weil alles darauf gebaut ist, etwa 120 Volt und '
         '60 Hertz in den USA.'),
        ('Und wenn du etwas nicht weisst?', '«Gute Frage, das habe ich nicht untersucht – ich schaue nach.» Das ist '
         'besser als raten.'),
    ]),
}
assert set(ERKLAERUNG) == set(HAUPTTEIL)


def folienbilder(ordner):
    """Rendert die Folien des Hauptteils aus dem PDF als JPG; gibt {Folie: Pfad} zurück."""
    if not FOLIEN_PDF.exists():
        raise SystemExit(f'{FOLIEN_PDF} fehlt: zuerst bauen.sh laufen lassen (PDF der Folien).')
    subprocess.run(['pdftoppm', '-jpeg', '-jpegopt', 'quality=85', '-r', '100', '-f', '1', '-l', str(len(HAUPTTEIL)),
                    str(FOLIEN_PDF), str(ordner / 'f')], check=True)
    bilder = sorted(ordner.glob('f-*.jpg'))
    assert len(bilder) == len(HAUPTTEIL), 'Das PDF der Folien hat zu wenige Seiten.'
    return {nr: pfad for nr, pfad in enumerate(bilder, 1)}


def abschnitt(nr, key):
    d, k, e = DREHBUCH[key], KARTEN[key], ERKLAERUNG[key]
    out = [para(f'Folie {nr} · {d["titel"]}', b=True, sz=24, after=20, keep=True),
           para(f'Zeitfenster {k["zeit"]} · Klicks: {e["klicks"]}', sz=17, after=0, keep=True),
           image(f'rIdFolie{nr}', 4.6, 4.6 * 9 / 16, 100 + nr, f'Folie {nr}', f'Folie {nr}: {d["titel"]}'),
           para('', after=60),
           para('**Was du siehst**', sz=21, after=20, keep=True),
           items([T(x) for x in e['sieht']], letters=False, sz=19),
           para('**Was du sagst**', sz=21, after=20, keep=True)]
    out += [para(T(regie_fett(t)), sz=19, after=50) for t in d['text']]
    if k['weiter']:
        out.append(para(T(regie_fett('→ Überleitung: ' + k['weiter'])), sz=19, after=50))
    if d.get('freiwillig'):
        out.append(para('**Freiwillig, wenn Zeit bleibt:** ' + T(regie_fett(d['freiwillig'])), sz=19, after=50))
    out.append(para('**Wenn jemand fragt**', sz=21, after=20, keep=True))
    for frage, antwort in e['fragen']:
        out.append(para(f'**{frage}**', sz=19, after=10, keep=True))
        out.append(para(T(antwort), sz=19, after=70))
    return out


def main():
    b = []
    b.append(para('Der Stromkrieg – Erklärdokument zur Präsentation', b=True, sz=34, jc='center', after=60))
    b.append(para('Pro Folie: was zu sehen ist, was du sagst und wie du auf Fragen antwortest · Vortrag am 10. Dezember '
                  '2026', jc='center', after=200))
    b.append(heading('So benutzt du das Dokument'))
    b.append(items([
        'Jede Folie hat eine eigene Seite: oben das Bild der Folie (so sieht sie nach allen Klicks aus), dann «Was du '
        'siehst», «Was du sagst» und «Wenn jemand fragt».',
        '«Was du sagst» ist derselbe Text wie im Drehbuch. **[Fett in Klammern]** ist Regie, z. B. **[Klick]**. Sag den '
        'Text in eigenen Worten; nur Einstieg und Schlusssatz fast wörtlich.',
        '«Wenn jemand fragt» sind Erweiterungen für Rückfragen, nicht für den Vortrag. Die Nummern [n] sind dieselben '
        'wie im Handout; so kannst du sagen, woher du es weisst.',
        'Zeit: 10 Minuten, geplant sind 8:50. Video auf Folie 6: START 0:00, STOPP 0:35.',
    ], letters=False))
    b.append(para('', after=80))
    b.append(heading('Der rote Faden'))
    b.append(items([T(x) for x in [
        '**Leitfrage:** Warum setzte sich Teslas Wechselstrom gegen Edisons Gleichstrom durch – und was zeigt das über '
        'den Aufstieg der USA?',
        '**These:** Nicht der berühmtere Erfinder gewann, sondern das billigere System mit dem stärkeren Geldgeber.',
        '**Stärkste Belege:** In Chicago war Wechselstrom 1893 fast 30 % billiger (399’000 statt 554’000 Dollar) '
        '{doe}. Morgan, Edisons Geldgeber {edisonEB}, schmiedete 1892 General Electric {morgan}, das bis 1896 ebenfalls '
        'auf Wechselstrom setzte {doe}.',
        '**Weltmacht USA:** In diesen Jahren überholten die USA Grossbritannien {bairoch}; Elektromotoren trieben die '
        'Fabriken an {devine}; Grosskonzerne prägten die Wirtschaft.',
    ]], letters=False))
    b.append(para('', after=80))
    b.append(heading('Die Folien auf einen Blick'))
    b.append(table([[str(nr), DREHBUCH[key]['titel'], KARTEN[key]['zeit'], ERKLAERUNG[key]['klicks']]
                    for nr, key in enumerate(HAUPTTEIL, 1)]
                   + [['14–16', 'Anhang: Quellen (2 Folien) und Bildnachweis, nur bei Nachfragen', '–', '–']],
                   [700, 5752, 1400, 1400], head=['Folie', 'Kernaussage (Titel)', 'Zeit', 'Klicks'], sz=18))

    with tempfile.TemporaryDirectory() as tmp:
        pfade = folienbilder(Path(tmp))
        for nr, key in enumerate(HAUPTTEIL, 1):
            b.append(PB)
            b += abschnitt(nr, key)
        b.append(PB)
        b.append(heading('Anhang: Folien 14 bis 16'))
        b.append(para('Zwei Folien mit allen Quellen im IEEE-Format und eine Folie mit dem Bildnachweis. Zeige sie nur, '
                      'wenn jemand nach Quellen oder Bildern fragt. Die Liste unten ist dieselbe wie im Handout.',
                      after=100))
        b.append(heading(f'Die {len(Z.eintraege())} Quellen'))
        b.append(references(Z.eintraege()))
        build(ZIEL, b, 'Der Stromkrieg – Erklärdokument', bilder={f'rIdFolie{nr}': pfad for nr, pfad in pfade.items()})


if __name__ == '__main__':
    if not shutil.which('pdftoppm'):
        raise SystemExit('pdftoppm fehlt (Paket poppler-utils).')
    main()
