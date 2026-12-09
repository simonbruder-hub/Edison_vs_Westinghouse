"""Erklärdokument zur Präsentation, gesetzt mit LaTeX wie ein Drehbuch.

Pro Folie: Bild der Folie, was darauf steht, was ich sage, mögliche Fragen und woher ich es weiss;
dazu Backup, Schwachstellen, Entscheide, Stand der Unterlagen und Probeplan.
Aufruf: python3 scripts/erklaerdokument.py   → vorbereitung/Erklaerdokument_Stromkrieg.pdf
Braucht das PDF der Folien (abgabe/Praesentation_Stromkrieg_Bruder.pdf, aus bauen.sh), pdftoppm und latexmk.
Der Sprechtext kommt aus drehbuch.py, Zeitfenster und Überleitungen aus karten.py.
"""
import re
import shutil
import subprocess
import tempfile
from pathlib import Path

from drehbuch import DREHBUCH, sekunden
from karten import HAUPTTEIL, KARTEN
from quellen import ROOT, gemeinsame_zitate, offene_seitenzahlen

Z = gemeinsame_zitate()
FOLIEN_PDF = ROOT / 'abgabe' / 'Praesentation_Stromkrieg_Bruder.pdf'
ZIEL = ROOT / 'vorbereitung' / 'Erklaerdokument_Stromkrieg.pdf'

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
    'systeme': dict(klicks='2', ohne=['Edisons Motive', 'Der Transformator braucht'], sieht=[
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
        ('War Wechselstrom gefährlicher?', 'Teilweise ja: Bei gleicher Spannung löst Wechselstrom leichter '
         'Herzkammerflimmern aus. Gefährlich ist vor allem die Hochspannung; darum wird sie vor dem Haus wieder '
         'heruntertransformiert.'),
        ('War Edisons Sorge nur vorgeschoben?', 'Nein. Seine Motive waren gemischt, teils eigennützig. Er glaubte aber '
         'auch, Wechselstrom schade lebenden Zellen mehr und Hochspannung gehöre nicht über öffentliche Strassen; Ende '
         '1889 starben in New York mindestens fünf Menschen an Hochspannungsleitungen {edpCW}. 1889 schrieb er, '
         'nichts rechtfertige Hochspannung und Wechselstrom {edison89}.'),
    ]),
    'video': dict(klicks='Video anklicken', ohne=['Das Video behandelt', 'Später im Video'], sieht=[
        'Vorschaubild des ARTE-Videos «Tesla: Gegen den Strom» mit Play-Knopf; darunter die Quellenzeile mit '
        '«abspielen 0:00 bis 0:35» und dem Link.',
        'Klick direkt auf das Video, nicht auf die Leertaste: START 0:00. Bei 0:35 hält es an; sonst nochmals aufs '
        'Video klicken (STOPP 0:35).',
        'Im Film: Teslas Erfindungen (Robotik, Neonlicht, Radio, Röntgenstrahlen, Wechselstrom), die Einheit, die '
        'Automarke und David Bowie; dann die Frage, wie ein Wissenschaftler Künstler inspirieren konnte.',
        'Ohne Internet bleibt nur das Vorschaubild stehen: dann das Video weglassen.',
    ], fragen=[
        ('Das Video behandelt den Stromkrieg ja gar nicht?', 'Richtig. Ich zeige es, weil es zeigt, wie Tesla heute '
         'gesehen wird: als Erfinder von fast allem und als Kultfigur {video}. Genau dieses Bild prüfe ich auf Folie 11; '
         'die Fakten zum Stromkrieg sage ich selbst.'),
        ('Hat Tesla wirklich Radio und Röntgenstrahlen erfunden?', 'Er hat daran geforscht, aber nicht allein: Die '
         'Röntgenstrahlen entdeckte Wilhelm Röntgen 1895, und beim Radio gilt meist Marconi als Pionier. Das gehört zum '
         'Bild «Tesla erfand alles»; es steht nicht in meinen Quellen.'),
        ('Worum geht es im ganzen Video?', 'Um Teslas Wirkung auf Kunst und Popkultur: ein Künstler an einer '
         'elektrischen Oper, das Foto von 1899 als Fotomontage, Teslas Absturz in die Armut, Tesla als Vorlage für den '
         'verrückten Wissenschaftler in Superman (1941) und die nie aufgeführte Oper «Looking for Tesla» {video}.'),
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
         'tötete, um ihn als gefährlich darzustellen {edpCW}. In einem eigenen Rundschreiben (Edison Papers) schreibt er, '
         'Edison habe ihn sofort in sein Privatlabor eingeladen und ihm alle Geräte zur Verfügung gestellt.'),
        ('Warum ausgerechnet ein Generator von Westinghouse?', 'Edisons Verbündete beschafften ihn, damit man den Tod '
         'mit Westinghouse und Wechselstrom verband; Edison selbst beschaffte ihn nicht {edpCW}.'),
        ('Was heisst «Strom des Henkers»?', 'So brandmarkten Edison und seine Firma den Wechselstrom von '
         'Westinghouse («executioner’s current»). Sie spielten mit der Angst und verlangten mehr Aufsicht über die '
         'Stromfirmen {edpCW}.'),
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
        ('Hat Edison nie Wechselstrom versucht?', 'Doch. Er verbesserte sein System und versuchte eigene '
         'Wechselstrom-Bauteile, aber zu wenig und zu spät, um Westinghouse einzuholen {edpCW}.'),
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
    'mythen': dict(klicks='3', ohne=['Topsy wurde', 'Wie hartnäckig', 'Das Blitz-Foto', 'Die Karikatur'], sieht=[
        'Links die Karikatur «The Electric Light» von 1880: Edison (links) ringt mit Charles Brush, dem Pionier der '
        'Bogenlampe; darunter die Legende und der Bildnachweis.',
        'Rechts drei Kästen mit Mythos und Befund, per Klick nacheinander: Elefant, 50’000 Dollar, Tesla allein.',
    ], fragen=[
        ('Woher kommt die Elefanten-Geschichte?', 'Die Elefantenkuh Topsy wurde 1903 im Luna Park auf Coney Island '
         'getötet. Der Film darüber trägt Edisons Namen, aber Edison war nicht beteiligt {topsy}. Selbst die Seite des '
         'US-Energieministeriums schreibt, Edison habe öffentlich Tiere getötet {doe}: So hartnäckig ist der Mythos.'),
        ('Hat Edison Tesla um 50’000 Dollar betrogen?', 'Belegt ist das nicht. In Teslas eigenem Bericht von 1919 machte '
         '«der Manager» das Versprechen und nannte es dann einen «practical joke» {tesla19}, S. 63. Edisons Satz vom '
         '«amerikanischen Humor» stammt aus späteren Erzählungen.'),
        ('Warum zeigst du ein Bild mit Brush?', 'Es stammt von 1880, Jahre bevor Tesla nach New York kam. Schon damals '
         'stellte man den Wettbewerb als Duell zweier Erfinder dar.'),
        ('Ist Teslas Blitz-Foto von 1899 echt?', 'Nein, eine bewusste Inszenierung, eine Fotomontage. Das zeigt sogar '
         'das Video von vorhin {video}: Das Foto machte Tesla zum modernen Prometheus.'),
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

# Teile des Vortrags und die Folien darin (Schlüssel wie in karten.py)
TEILE = [
    ('Einstieg (Folien 1 bis 3)', ['titel', 'these', 'grafik']),
    ('Ausgangslage (Folien 4 bis 6)', ['erfinder', 'systeme', 'video']),
    ('Verlauf (Folien 7 und 8)', ['verlauf1', 'verlauf2']),
    ('Gründe und Vergleich (Folien 9 und 10)', ['warum', 'europa']),
    ('Mythen und heute (Folien 11 und 12)', ['mythen', 'heute']),
    ('Fazit (Folie 13)', ['fazit']),
]
assert [k for _, keys in TEILE for k in keys] == HAUPTTEIL

KURZ = {
    'titel': 'Titelbild', 'these': 'These und Leitfrage', 'grafik': 'USA überholen Grossbritannien',
    'erfinder': 'Erfinder und Geldgeber', 'systeme': 'Sicherer gegen billiger', 'video': 'Video',
    'verlauf1': '1882 bis 1890', 'verlauf2': '1891 bis 1896', 'warum': 'Kosten und Kapital',
    'europa': 'Blick nach Europa', 'mythen': 'Drei Mythen', 'heute': 'Und heute?', 'fazit': 'Fazit',
}

# Rechnungen und Tabellen unter «Woher ich das weiss» (LaTeX; @schluessel@ wird zur Quellennummer)
EXTRA = {
    'grafik': '\n'.join([
        r'\begin{center}\small',
        r'\begin{tabular}{@{}lrrrr@{}}\toprule',
        r'Anteil an der Weltindustrie in \% & 1860 & 1880 & 1900 & 1913 \\ \midrule',
        r'USA & 7,2 & 14,7 & 23,6 & \textbf{32,0} \\',
        r'Grossbritannien & 19,9 & \textbf{22,9} & 18,5 & 13,6 \\',
        r'Deutschland & 4,9 & 8,5 & 13,2 & 14,8 \\ \bottomrule',
        r'\end{tabular}\par\smallskip',
        r'Schätzwerte nach Bairoch @bairoch@. 1913 hatten die USA mehr als Grossbritannien und Deutschland zusammen.',
        r'\end{center}']),
    'systeme': '\n'.join([
        r'\[ P = U \cdot I, \qquad P_\mathrm{V} = I^2 \cdot R \qquad\Longrightarrow\qquad',
        r'10 \cdot U \;\rightarrow\; \tfrac{1}{10}\, I \;\rightarrow\; \tfrac{1}{100}\, P_\mathrm{V} \]',
        r'Gleiche Leistung, gleiche Leitung: Wer die Spannung verzehnfacht, braucht einen Zehntel des Stroms und',
        r'verliert nur einen Hundertstel in der Leitung.']),
    'verlauf2': '\n'.join([
        r'\[ 1 - \frac{399\,000}{554\,000} = 0{,}28 \qquad\Longrightarrow\qquad',
        r'\text{Wechselstrom war fast 30\,\% billiger.} \]',
        r'Nicht umgekehrt rechnen: \(554\,000 / 399\,000 = 1{,}39\), Gleichstrom wäre also 39\,\% teurer gewesen.']),
}

SCHWACHSTELLEN = [
    ('«Die Grafik beweist doch nichts.»',
     'Stimmt. Es sind Schätzwerte für Stichjahre {bairoch}. Ich zeige einen Zusammenhang, keinen Beweis; auch Stahl, '
     'Bahn und der grosse Binnenmarkt zählten.'),
    ('«Die Zahlen aus Chicago stammen von einer Regierungsseite, nicht aus einem Archiv.»',
     'Ja, das US-Energieministerium {doe} fasst die Geschichte populär zusammen. Die Originalangebote habe ich nicht '
     'gesehen; ich sage deshalb «laut US-Energieministerium».'),
    ('«Dieselbe Seite schreibt, Edison habe Tiere getötet. Ist sie dann glaubwürdig?»',
     'Gute Frage. Für die Kampagne nehme ich die Edison Papers {edpCW}, für die Zahlen das Ministerium. Eine Quelle kann '
     'in einem Punkt vereinfachen und im anderen stimmen; das ist Quellenkritik.'),
    ('«War Edisons Sicherheitsargument nicht berechtigt?»',
     'Teilweise ja. Seine Motive waren gemischt {edpCW}, und Hochspannung ist gefährlich. Darum wird sie bis heute vor '
     'dem Haus heruntertransformiert.'),
    ('«Tesla war doch der eigentliche Held.»',
     'Tesla lieferte den Motor {kaick}. Entschieden haben aber Kosten und Kapital; das Heldenbild gehört zu den Mythen, '
     'das zeigt auch das Video.'),
    ('«Lauffen–Frankfurt war doch ein deutsches Projekt.»',
     'Ja, auch die AEG war dabei. Meine Quelle, das Historische Lexikon der Schweiz {steig}, nennt Brown und Oerlikon; '
     'darum spreche ich nur von Oerlikon.'),
    ('«Woher kommen 50 und 60 Hertz?»',
     'Das ist in der Literatur nicht ganz sicher. Ich sage nur, dass früh gewählte Standards bleiben.'),
    ('«Haben Sie Bairoch selbst gelesen?»',
     'Nein, die Zeitschrift ist nicht frei zugänglich. Die Werte sind oft zitiert; die genaue Seite habe ich nicht '
     'nachgeschlagen, darum steht sie im Handout ohne Seitenzahl.'),
    ('«Tesla hat doch den Lizenzvertrag zerrissen und so Westinghouse gerettet.»',
     'Die Geschichte ist berühmt, aber umstritten, und sie steht nicht in meinen Quellen. Darum habe ich sie '
     'weggelassen. Auch der Satz, Tesla wäre sonst der reichste Mann der Welt geworden, ist eine spätere Zuspitzung.'),
    ('«Tesla hat doch gezeigt, dass Wechselstrom harmlos ist: Er liess Strom durch seinen Körper fliessen.»',
     'Er zeigte das mit Strom sehr hoher Frequenz und liess so Lampen in seinen Händen leuchten. Für den Strom aus dem '
     'Netz mit 50 oder 60 Hertz gilt das nicht; Hochspannung ist dort tödlich. Auch das steht nicht in meinen Quellen.'),
]

ENTSCHEIDE = [
    '**Firmen und Geld statt Duell.** Das Modul heisst «Weltmacht USA». Darum stehen Morgan, Westinghouse und General '
    'Electric im Zentrum, nicht die Frage, wer der grössere Erfinder war.',
    '**Eine These mit Zahlen.** Das Kostenargument belege ich mit Chicago 1893 {doe}, den Aufstieg der USA mit Bairoch '
    '{bairoch} und Devine {devine}.',
    '**Das Bild von 1880.** Die Karikatur Edison gegen Brush zeigt, dass das Duell-Bild älter ist als Tesla. So führe '
    'ich zu den Mythen.',
    '**Nur 35 Sekunden Video.** Der ARTE-Film behandelt nicht den Stromkrieg, sondern Tesla als Kultfigur. Ich zeige '
    'nur den Einstieg, als Beispiel für das Bild, das ich auf Folie 11 prüfe; die Fakten sage ich selbst.',
    '**Wenige Quellen.** 14 Quellen: 1 Doku, 5 Schriften, 8 Online-Quellen, fast alle frei zugänglich, dazu die '
    'Primärquellen von Edison {edison89} und Tesla {tesla19}.',
    '**Ein Bezug zur Schweiz.** Charles Brown, Oerlikon und die BBC in Baden {steig}: nah am Publikum in Windisch.',
    '**Keine Diskussion.** Der Vortrag endet mit dem Fazit und «Danke – Fragen?». Die Fassung mit Diskussion ist nur '
    'vorbereitet. Das Handout verteile ich erst am Schluss.',
]

OFFEN = [
    ('Devine {devine} (freiwillig): S. 350 ist Tabelle 2 zur Produktivität, nicht die gesuchte. Gesucht ist die Tabelle '
     'mit dem Anteil der Elektromotoren (knapp 5 % 1899, rund 78 % 1929); bis dahin bleibt der Verweis ohne Seite.',
     'https://gwern.net/doc/economics/automation/1983-devine.pdf'),
    ('Video {video}: Das Datum steht unter dem Video (Kanal: ARTE).', 'https://youtu.be/nQBeuDoOgL8'),
    ('US-Energieministerium {doe}: Autorin oder Autor und Datum stehen oben auf der Seite.',
     'https://www.energy.gov/articles/war-currents-ac-vs-dc-power'),
]

PROBEPLAN = [
    (r'Mittwoch, 9.\,12., abends', 'etwa 1 Stunde',
     ['Dieses Drehbuch einmal ganz lesen, mit den Folien daneben.',
      'Zwei Durchläufe laut und stehend, mit Karteikarten, Klicks und Stoppuhr. Ziel: rund 8:50.',
      'Die Boxen «Mögliche Fragen» und Teil 9 laut beantworten, je höchstens 30 Sekunden.',
      'Karteikarten und Handout drucken; Folien auf USB-Stick, zusätzlich als PDF.']),
    (r'Donnerstag, 10.\,12., morgens', '20 Minuten',
     ['Einstieg (Folien 1 und 2) und Schlusssatz einmal laut.',
      'Die Kernaussagen der 13 Folien im Kopf durchgehen (Seite «Ablauf auf einen Blick»).']),
    (r'Donnerstag, 10.\,12., im Raum', 'vor dem Vortrag',
     ['Folien starten; Folie 6 mit Ton testen: Startet das Video bei 0:00? Kommt Werbung? Hält es bei 0:35 an?',
      'Geht das Video nicht: weglassen und nur den ersten Satz der Karte sagen.',
      'Handout bereitlegen und erst nach «Danke – Fragen?» verteilen.']),
]

PRAEAMBEL = r"""\documentclass[10pt,a4paper]{article}
\usepackage[T1]{fontenc}
\usepackage[utf8]{inputenc}
\usepackage[nswissgerman]{babel}
\usepackage{librebaskerville}
\usepackage[default,lf]{sourcesanspro}
\usepackage{amsmath,amssymb}
\usepackage[italic]{mathastext}
\usepackage{microtype}
\usepackage[a4paper,left=21mm,right=21mm,top=19mm,bottom=22mm]{geometry}
\usepackage{graphicx,xcolor,enumitem,needspace,titlesec,booktabs,tabularx,fancyhdr,tikz,tocloft}
\usepackage[most]{tcolorbox}
\definecolor{navy}{HTML}{0A1A35}
\definecolor{linie}{HTML}{4F5FA8}
\definecolor{papier}{HTML}{C2CFDE}
\usepackage[colorlinks=true,linkcolor=navy,urlcolor=navy]{hyperref}
\hypersetup{pdftitle={Der Stromkrieg - Drehbuch zur Präsentation},pdfauthor={Simon Bruder},pdflang={de-CH}}
\linespread{1.08}
\setlength{\parindent}{0pt}
\setlength{\parskip}{3pt}
\setlist{itemsep=1.5pt,topsep=2pt,leftmargin=4.5mm,label={\color{linie}\textbullet}}
\color{navy!92!black}
% Seiten: Fusszeile wie ein Folienrand
\pagestyle{fancy}\fancyhf{}
\renewcommand{\headrulewidth}{0pt}
\renewcommand{\footrulewidth}{0.4pt}
\renewcommand{\footrule}{{\color{linie}\hrule width\headwidth height\footrulewidth\vskip2pt}}
\fancyfoot[L]{\footnotesize\color{linie}Der Stromkrieg \textperiodcentered{} Drehbuch zur Präsentation}
\fancyfoot[R]{\footnotesize\color{linie}\thepage}
% Teile: kleine Marke, Titel in Baskerville, doppelte Linie wie der Folienrahmen
\titleformat{\section}[display]{\rmfamily\color{navy}}
  {\sffamily\footnotesize\bfseries\color{linie}TEIL \thesection}{1pt}{\LARGE}
  [\vspace{2pt}{\color{linie}\titlerule[0.6pt]\vspace{1.4pt}\titlerule[0.3pt]}]
\titlespacing*{\section}{0pt}{0pt}{10pt}
\setcounter{secnumdepth}{1}
\setcounter{tocdepth}{2}
\renewcommand{\contentsname}{Inhalt}
\renewcommand{\cfttoctitlefont}{\rmfamily\LARGE\color{navy}}
\renewcommand{\cftsecfont}{\rmfamily\color{navy}}
\renewcommand{\cftsecpagefont}{\rmfamily\color{navy}}
\renewcommand{\cftsubsecfont}{\sffamily}
\setlength{\cftbeforesecskip}{5pt}
% Bausteine
\newcommand{\etikett}[1]{{\sffamily\scriptsize\bfseries\color{linie}\addfontfeatures{}#1}\par\vspace{1pt}}
\renewcommand{\etikett}[1]{{\sffamily\scriptsize\bfseries\color{linie}#1}\par\vspace{1pt}}
\newcommand{\regie}[1]{{\color{linie}\itshape\small[#1]}}
\newcommand{\rahmenzahl}[1]{\begin{tikzpicture}[baseline=(n.base)]
  \draw[linie,line width=0.7pt] (0,0) -- (9mm,0) (0,8.5mm) -- (9mm,8.5mm);
  \node[navy,font=\rmfamily\Large] (n) at (4.5mm,4mm) {#1};\end{tikzpicture}}
\newcommand{\zeit}[1]{\colorbox{navy}{\color{white}\sffamily\small\bfseries\,#1\,}}
\newcommand{\folienkopf}[4]{\phantomsection\addcontentsline{toc}{subsection}{Folie #1: #2}%
  \noindent\rahmenzahl{#1}\hspace{3mm}{\rmfamily\Large\color{navy}#2}\hfill\zeit{#3}\par\vspace{2pt}
  {\rmfamily\itshape\color{linie}#4}\par\vspace{6pt}}
\newtcolorbox{sprechtext}{enhanced,breakable,colback=papier!30,colframe=papier!30,boxrule=0pt,arc=0pt,
  borderline west={2.2pt}{0pt}{navy},left=4mm,right=3mm,top=2mm,bottom=2mm,before skip=6pt,after skip=6pt}
\newtcolorbox{fragen}[1]{enhanced,breakable,colback=white,colframe=navy,coltitle=white,boxrule=0.6pt,arc=0pt,
  fonttitle=\sffamily\scriptsize\bfseries,title=#1,left=3mm,right=3mm,top=1.5mm,bottom=1.5mm,
  before skip=6pt,after skip=6pt}
\newtcolorbox{einwand}{enhanced,breakable,colback=papier!25,colframe=papier!25,boxrule=0pt,arc=0pt,
  borderline west={1.6pt}{0pt}{linie},left=3.5mm,right=3mm,top=1.5mm,bottom=1.5mm,before skip=4pt,after skip=4pt}
\newcommand{\kasten}{\makebox[1.3em][l]{\color{linie}$\square$}}
\begin{document}
"""

TITELBLATT = r"""\thispagestyle{empty}
\vspace*{4mm}
\begin{center}
\fcolorbox{linie}{white}{\includegraphics[width=0.9\textwidth]{@BILD@}}\par
\vspace{12mm}
{\rmfamily\fontsize{30}{36}\selectfont\color{navy}Drehbuch zur Präsentation\par}
\vspace{4mm}
{\rmfamily\itshape\Large\color{linie}Was auf jeder Folie steht, was ich sage und warum\par}
\vspace{9mm}
{\color{linie}\rule{0.55\textwidth}{0.6pt}\par\vspace{-8.5pt}\rule{0.55\textwidth}{0.3pt}\par}
\vspace{7mm}
{\large Referat im Modul «Weltmacht USA» \textperiodcentered{} FHNW\par}
\vspace{2.5mm}
{\large Simon Bruder \textperiodcentered{} Dozent: Stephan Schwarz\par}
\vspace{2.5mm}
{\large Vortrag am Donnerstag, 10.\,Dezember 2026\par}
\vfill
{\small\color{linie}Stand: 9.\,Dezember 2026 \textperiodcentered{} Fassung mit Video (Folie 6: 0:00 bis 0:35)
\textperiodcentered{} 14 Quellen, Nummern wie im Handout\par}
\end{center}
\newpage
\tableofcontents\thispagestyle{fancy}
\vspace{8mm}
\etikett{SO IST DAS DREHBUCH AUFGEBAUT}
Pro Folie eine Seite: links das Bild der Folie, wie es nach allen Klicks aussieht, rechts was darauf steht und wann ich
klicke. Darunter der Text, den ich sage (\regie{Regie} in Klammern), die Fragen, die kommen könnten, und woher ich die
Fakten habe. Die Nummern in eckigen Klammern sind dieselben wie im Handout und auf den Quellenfolien. Den Text sage ich
in eigenen Worten; nur Einstieg und Schlusssatz lerne ich fast wörtlich.
\newpage
"""


def tex(s):
    """Text für LaTeX: Sonderzeichen schützen; [Regie] farbig, **fett**, Quellen {k} als [n]."""
    s = re.sub(r'\[([^\]]*)\]', '\x01\\1\x02', s)  # Regie vor den Quellennummern markieren
    s = Z.text(s)
    for alt, neu in (('\\', r'\textbackslash{}'), ('&', r'\&'), ('%', r'\%'), ('$', r'\$'), ('#', r'\#'),
                     ('_', r'\_'), ('{', r'\{'), ('}', r'\}'), ('~', r'\textasciitilde{}'), ('^', r'\^{}')):
        s = s.replace(alt, neu)
    s = s.replace('→', r'$\rightarrow$').replace('·', r'\textperiodcentered{}').replace('²', r'\textsuperscript{2}')
    s = re.sub(r'\*\*(.+?)\*\*', r'\\textbf{\1}', s)
    return s.replace('\x01', r'\regie{').replace('\x02', '}')


def extra(key):
    """LaTeX-Zusatz einer Folie; @schluessel@ wird zur Quellennummer."""
    return re.sub(r'@(\w+)@', lambda m: Z.text('{' + m.group(1) + '}'), EXTRA[key]) if key in EXTRA else ''


def dauer(zeit):
    s = sekunden(zeit)
    return f'{s // 60}:{s % 60:02d}'


def liste(punkte):
    return r'\begin{itemize}' + ''.join(rf'\item {tex(x)}' for x in punkte) + r'\end{itemize}'


def folie(nr, key, bild):
    d, k, e = DREHBUCH[key], KARTEN[key], ERKLAERUNG[key]
    t = [rf'\folienkopf{{{nr}}}{{{tex(KURZ[key])}}}{{Simon \textperiodcentered{{}} {dauer(k["zeit"])}}}'
         rf'{{«{tex(d["titel"])}»}}',
         r'\noindent\begin{minipage}[t]{0.5\linewidth}\vspace{0pt}',
         rf'\fcolorbox{{linie}}{{white}}{{\includegraphics[width=\dimexpr\linewidth-2\fboxsep-2\fboxrule\relax]'
         rf'{{{bild}}}}}',
         r'\end{minipage}\hfill',
         r'\begin{minipage}[t]{0.46\linewidth}\vspace{0pt}',
         r'\etikett{AUF DER FOLIE}',
         liste(e['sieht']),
         r'\vspace{3pt}{\small\color{linie}Zeitfenster ' + tex(k['zeit']) + r' \textperiodcentered{} Klicks: '
         + tex(e['klicks']) + r'}',
         r'\end{minipage}\par',
         r'\begin{sprechtext}\etikett{ICH SAGE}']
    t += [tex(x) + r'\par' for x in d['text']]
    if k['weiter']:
        t.append(r'{\color{linie}$\rightarrow$}~\textit{Überleitung:} ' + tex(k['weiter']) + r'\par')
    if d.get('freiwillig'):
        t.append(r'{\color{linie}$+$}~\textit{Freiwillig, wenn Zeit bleibt:} ' + tex(d['freiwillig']) + r'\par')
    t.append(r'\end{sprechtext}')
    t.append(r'\begin{fragen}{' + ('MÖGLICHE FRAGE' if len(e['fragen']) == 1 else 'MÖGLICHE FRAGEN') + '}')
    t.append(r'\par\smallskip '.join(rf'\textit{{«{tex(f)}»}}\newline {tex(a)}' for f, a in e['fragen']))
    t.append(r'\end{fragen}')
    # Hintergrund ohne Doppelungen: Fragen stehen schon in der Box, der Merksatz in der Rechnung
    wissen = [w for w in d['wissen'] if not w.startswith('Mögliche Frage')
              and not (key in EXTRA and w.startswith('Merksatz'))
              and not any(w.startswith(x) for x in e.get('ohne', []))]
    t.append(r'\etikett{WOHER ICH DAS WEISS}{\small')
    t.append(extra(key))
    t.append(liste(wissen) + '}')
    return '\n'.join(t)


def front(stellen, quellen_offen):
    """Der rote Faden und der Ablauf auf einen Blick (vor Teil 1)."""
    zeilen = '\n'.join(rf'{nr} & {tex(DREHBUCH[key]["titel"])} & {tex(KARTEN[key]["zeit"])} & '
                       rf'{tex(ERKLAERUNG[key]["klicks"])} \\'
                       for nr, key in enumerate(HAUPTTEIL, 1))
    return '\n'.join([
        r'\section*{Der rote Faden}\addcontentsline{toc}{section}{Der rote Faden}',
        r'{\color{linie}\titlerule[0.6pt]\vspace{1.4pt}\titlerule[0.3pt]}\vspace{8pt}',
        r'\begin{sprechtext}',
        r'\etikett{LEITFRAGE}',
        tex('Warum setzte sich Teslas Wechselstrom gegen Edisons Gleichstrom durch – und was zeigt das über den Aufstieg '
            'der USA?') + r'\par\medskip',
        r'\etikett{THESE}',
        r'{\rmfamily\large ' + tex('Nicht der berühmtere Erfinder gewann, sondern das billigere System mit dem stärkeren '
                                   'Geldgeber.') + r'\par}\medskip',
        r'\etikett{DREI GRÜNDE}',
        liste(['**Kosten:** Hohe Spannung, wenige grosse Kraftwerke; in Chicago 1893 fast 30 % billiger {doe}.',
               '**Kapital:** Westinghouse investierte {kaick}; Morgan schmiedete 1892 General Electric {morgan}, das bis '
               '1896 ebenfalls auf Wechselstrom setzte {doe}.',
               '**Kampagne:** Tierversuche und elektrischer Stuhl machten Angst {edpCW}, hielten Wechselstrom aber nicht '
               'auf.']),
        r'\medskip\etikett{SCHLUSSSATZ}',
        r'{\rmfamily\itshape\large ' + tex('«Edison hatte den Namen, Tesla die Technik. Gewonnen hat das System mit dem '
                                           'Geld dahinter.»') + r'\par}',
        r'\end{sprechtext}',
        r'\vspace{6mm}',
        r'\section*{Ablauf auf einen Blick}\addcontentsline{toc}{section}{Ablauf auf einen Blick}',
        r'{\color{linie}\titlerule[0.6pt]\vspace{1.4pt}\titlerule[0.3pt]}\vspace{6pt}',
        r'{\small\begin{tabularx}{\linewidth}{@{}rXll@{}}\toprule',
        r'\textbf{Folie} & \textbf{Kernaussage (Titel der Folie)} & \textbf{Zeit} & \textbf{Klicks} \\ \midrule',
        zeilen,
        r'14--16 & Backup: Quellen und Bildnachweis, nur bei Nachfragen & -- & -- \\ \bottomrule',
        r'\end{tabularx}}',
        r'\par\medskip{\small\color{linie}' + tex(f'10 Minuten, geplant 8:50, gut eine Minute Reserve. Im Handout stehen '
                                                  f'noch {stellen} Verweise bei {quellen_offen} Quellen ohne Seitenzahl.')
        + r'}',
        r'\clearpage',
    ])


def dokument(bilder):
    stellen, quellen_offen, _ = offene_seitenzahlen()
    t = [PRAEAMBEL, TITELBLATT.replace('@BILD@', bilder[1]), front(stellen, quellen_offen)]
    nr = 0
    for titel, keys in TEILE:
        t.append(r'\clearpage' + rf'\section{{{tex(titel)}}}')
        for i, key in enumerate(keys):
            nr += 1
            if i:
                t.append(r'\clearpage')
            t.append(folie(nr, key, bilder[nr]))
    t.append(r'\clearpage\section{Backup (Folien 14 bis 16)}')
    t.append(tex('Zwei Folien mit allen 14 Quellen im IEEE-Format und eine Folie mit dem Bildnachweis. Ich zeige sie '
                 'nur, wenn jemand nach Quellen oder Bildern fragt; die Nummern sind dieselben wie im Handout. Die drei '
                 'historischen Bilder (Stich von 1889, Karikatur von 1880, Hinrichtung 1890) stammen aus National '
                 'Geographic History; dazu kommen die Porträts und der Schriftzug von Westinghouse.')
             + r'\par\medskip')
    t.append(r'\etikett{DIE 14 QUELLEN}{\small\begin{enumerate}[label={[\arabic*]},leftmargin=8mm,itemsep=2.5pt]')
    t += [rf'\item {tex(text)}' for _, text in Z.eintraege()]
    t.append(r'\end{enumerate}}')
    t.append(r'\clearpage\section{Schwachstellen und ehrliche Antworten}')
    t.append(tex('Diese Einwände könnten kommen. Die Antworten sind kurz und ehrlich; im Vortrag selbst muss ich nichts '
                 'davon sagen.') + r'\par\smallskip')
    t += [rf'\begin{{einwand}}\textit{{{tex(f)}}}\par {tex(a)}\end{{einwand}}' for f, a in SCHWACHSTELLEN]
    t.append(r'\clearpage\section{Meine Entscheide}')
    t.append(liste(ENTSCHEIDE))
    t.append(r'\vspace{8mm}\section{Stand der Unterlagen am 9.\,12.}')
    t.append(liste([
        '**Präsentation:** 13 Folien und 3 Folien Backup, Fassung mit Video. Die Fassung mit Diskussion (17 Folien) ist '
        'nur vorbereitet.',
        f'**Handout:** 3 Seiten, Endfassung; {stellen} Verweise bei {quellen_offen} Quellen stehen noch ohne Seitenzahl.',
        '**Karteikarten:** 19 Karten (13 Folien, 3 Diskussion, 3 Aussprache), dieselben Stichpunkte wie in den '
        'Sprechernotizen.',
        '**Weitere Unterlagen:** Drehbuch in Kurzform, Übungsheft, Playbook und Quellen-Checkliste sind auf demselben '
        'Stand.',
    ]))
    t.append(r'\etikett{NOCH OFFEN (JE WENIGE MINUTEN)}')
    t.append(r'\begin{itemize}[label={\kasten},itemsep=4pt]' + ''.join(
        rf'\item {tex(x)}\newline{{\footnotesize\url{{{url}}}}}' for x, url in OFFEN) + r'\end{itemize}')
    t.append(r'\clearpage\section{Probeplan bis Donnerstag}')
    for wann, wie_lange, was in PROBEPLAN:
        t.append(rf'\needspace{{30mm}}{{\rmfamily\large\color{{navy}}{wann}}}\hfill\zeit{{{wie_lange}}}\par'
                 r'\vspace{2pt}')
        t.append(r'\begin{itemize}[label={\kasten}]' + ''.join(rf'\item {tex(x)}' for x in was) + r'\end{itemize}')
        t.append(r'\vspace{5mm}')
    t.append(r'\end{document}')
    return '\n'.join(t)


def main():
    if not FOLIEN_PDF.exists():
        raise SystemExit(f'{FOLIEN_PDF} fehlt: zuerst bauen.sh laufen lassen (PDF der Folien).')
    tmp = Path(tempfile.mkdtemp(prefix='erklaer_'))
    try:
        subprocess.run(['pdftoppm', '-jpeg', '-jpegopt', 'quality=88', '-r', '130', '-f', '1', '-l',
                        str(len(HAUPTTEIL)), str(FOLIEN_PDF), str(tmp / 'folie')], check=True)
        bilder = {nr: p.name for nr, p in enumerate(sorted(tmp.glob('folie-*.jpg')), 1)}
        assert len(bilder) == len(HAUPTTEIL), 'Das PDF der Folien hat zu wenige Seiten.'
        (tmp / 'drehbuch.tex').write_text(dokument(bilder), encoding='utf-8')
        erg = subprocess.run(['latexmk', '-pdf', '-interaction=nonstopmode', '-halt-on-error', 'drehbuch.tex'],
                             cwd=tmp, capture_output=True)
        if erg.returncode != 0:
            print((tmp / 'drehbuch.log').read_text(encoding='utf-8', errors='replace')[-3000:])
            raise SystemExit('LaTeX-Fehler, siehe oben')
        ZIEL.parent.mkdir(exist_ok=True)
        shutil.copy(tmp / 'drehbuch.pdf', ZIEL)
    finally:
        shutil.rmtree(tmp)
    print('OK', ZIEL)


if __name__ == '__main__':
    main()
