"""Füllt die Folienstruktur mit dem Referat und erzeugt zwei Fassungen: mit und ohne Diskussionsfragen.

Eingabe:  assets/folien_struktur.pptx (25 Folien aus der Slidesgo-Vorlage «Reconstruction Era and the Gilded Age»),
          die Bilder aus latex/handout/bilder und das Titelvideo (scripts/titelvideo.py)
Ausgabe:  abgabe/Praesentation_Stromkrieg_Bruder.pptx, …_mit_Diskussion.pptx und …_ohne_Video.pptx
Aufruf:   python3 scripts/praesentation_vorlage.py
Sprechernotizen: die Karteikarten aus scripts/karten.py.
Aufbau (Geschichte, kein technischer Vortrag): 13 Folien mit Kernaussagen als Überschriften, danach der Anhang.
Folie 6 bindet das YouTube-Video «Tesla: Gegen den Strom» als Onlinevideo ein (braucht Internet).
Folie 1 zeigt den Stich von 1889 bildfüllend als Video; Morph, Galerie, Schwenken und Aufdecken führen durch den
Vortrag, das Fazit steht wieder vor der leuchtenden Stadt. Die Hauptfassung endet mit dem Fazit; die Fassung mit
Diskussion (nur vorbereitet) hat danach eine Folie mit drei Fragen.

Quellen: Markup {schluessel} wird zu [n]. Die Nummern folgen der ersten Nennung im Handout
(latex/handout/main.tex). Eine Quelle, die im Handout fehlt, bricht den Lauf ab.
"""
import copy
import json
import re
from xml.sax.saxutils import escape

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from animation import Timeline, rename, set_timing, set_transition
from quellen import ROOT, gemeinsame_zitate
from karten import notiz

A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
R_EMBED = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'
NAVY, NAVY2, PAPER, WEISS = (RGBColor(0x0A, 0x1A, 0x35), RGBColor(0x0A, 0x1C, 0x5E), RGBColor(0xC2, 0xCF, 0xDE),
                             RGBColor(0xFF, 0xFF, 0xFF))
SERIF, SANS = 'Libre Baskerville', 'Source Sans 3'
STRUKTUR = ROOT / 'assets' / 'folien_struktur.pptx'
OUT_OHNE = ROOT / 'abgabe' / 'Praesentation_Stromkrieg_Bruder.pptx'
OUT_MIT = ROOT / 'abgabe' / 'Praesentation_Stromkrieg_Bruder_mit_Diskussion.pptx'
OUT_OHNE_VIDEO = ROOT / 'abgabe' / 'Praesentation_Stromkrieg_Bruder_ohne_Video.pptx'
BILDER = ROOT / 'latex' / 'handout' / 'bilder'
PORTRAETS = ROOT / 'assets' / 'portraets'  # edison.jpg, tesla.jpg und nachweis.json (gemeinfreie Fotos)
VIDEO, POSTER = ROOT / 'assets' / 'titelvideo.mp4', ROOT / 'assets' / 'titelvideo_poster.jpg'
ENDBILD = ROOT / 'assets' / 'titelvideo_ende.jpg'  # letztes Bild des Videos: die leuchtende Stadt
# Onlinevideo (YouTube) auf Folie 6; läuft nur mit Internet, darunter steht der Link als Ersatz
YOUTUBE_ID = 'nQBeuDoOgL8'
VIDEO_BIS = 35  # Ausschnitt 0:00–0:35; der YouTube-Player hält danach von selbst an
YOUTUBE_EMBED = f'https://www.youtube.com/embed/{YOUTUBE_ID}?feature=oembed&start=0&end={VIDEO_BIS}&rel=0'
YOUTUBE_LINK = f'https://youtu.be/{YOUTUBE_ID}'
VIDEO_VORSCHAU = ROOT / 'assets' / 'video_poster.jpg'
SCHRIFTZUG = ROOT / 'assets' / 'westinghouse_schriftzug.png'  # Schriftzug der Firma, Ende 19. Jahrhundert

(I_INTRO, I_TITEL, I_AUBURN, I_LEITFRAGE, I_SPANNUNG, I_FIRMEN, I_V1, I_V2, I_WARUM, I_CHART, I_ZAHLEN, I_MYTHEN,
 I_HEUTE, I_FAZIT, I_KAPITEL, I_S1, I_S2, I_GRUPPEN, I_G1, I_G2, I_G3, I_DANKE, I_Q1, I_Q2, I_Q3) = range(25)
# Die Vorlagenfolien I_S1, I_S2 und I_GRUPPEN werden nicht mehr gebraucht (keine Aufgaben, keine Gruppenarbeit).

Z = gemeinsame_zitate()
T = Z.text


# ---------- Bausteine ----------
def set_paras(tf, texts, size=None, rich=False):
    """Ersetzt den Text und behält das Format der Vorlage (Absatz i nutzt Vorlagenabsatz i).

    {schluessel} wird zur Quellennummer; mit rich=True wird *kursiv* ausgewertet (IEEE-Einträge).
    """
    body = tf._txBody
    old = body.findall(A + 'p')
    for k, text in enumerate(texts):
        p = copy.deepcopy(old[min(k, len(old) - 1)])
        runs = p.findall(A + 'r')
        for el in list(p):
            if el.tag in (A + 'r', A + 'br', A + 'fld'):
                p.remove(el)
        if runs:
            base = copy.deepcopy(runs[0])
        else:
            base = etree.Element(A + 'r')
            etree.SubElement(base, A + 't')
        rpr = base.find(A + 'rPr')
        if rpr is None:
            rpr = etree.Element(A + 'rPr')
            base.insert(0, rpr)
        rpr.set('lang', 'de-CH')
        for h in rpr.findall(A + 'hlinkClick'):
            rpr.remove(h)
        if size:
            rpr.set('sz', str(int(size * 100)))
        end = p.find(A + 'endParaRPr')
        parts = re.split(r'(\*[^*]+\*)', T(text)) if rich else [T(text)]
        for part in parts:
            if not part:
                continue
            r = copy.deepcopy(base)
            if rich:
                if part.startswith('*'):
                    r.find(A + 'rPr').set('i', '1')
                    part = part[1:-1]
                else:
                    r.find(A + 'rPr').attrib.pop('i', None)
            r.find(A + 't').text = part
            if end is not None:
                end.addprevious(r)
            else:
                p.append(r)
        body.append(p)
    for p in old:
        body.remove(p)


def shapes_by_id(slide):
    out = {}

    def walk(shs):
        for sh in shs:
            out[sh.shape_id] = sh
            if sh.shape_type == 6:
                walk(sh.shapes)
    walk(slide.shapes)
    return out


def fill(slide, mapping, notes):
    """mapping: Form-ID → Text | [Absätze] | (Text oder Absätze, Schriftgrösse)."""
    sh = shapes_by_id(slide)
    for sid, val in mapping.items():
        size = None
        if isinstance(val, tuple):
            val, size = val
        set_paras(sh[sid].text_frame, val if isinstance(val, list) else [val], size)
    slide.notes_slide.notes_text_frame.text = T(notes)


def fill_table(table, rows, size=None):
    """size: eine Grösse für alle Zeilen oder eine Liste mit einer Grösse pro Zeile."""
    for r, row in enumerate(rows):
        for c, text in enumerate(row):
            set_paras(table.cell(r, c).text_frame, [text], size[r] if isinstance(size, list) else size)


def reset(slide):
    """Entfernt alles, was ein früherer Lauf dieses Skripts hinzugefügt hat (die Struktur stammt aus dem alten Foliensatz)."""
    for sh in list(slide.shapes):
        if not sh.name.startswith('Google Shape;') and sh.name not in ('!!Titel', '!!Untertitel'):
            sh._element.getparent().remove(sh._element)
    for old in slide._element.findall(P + 'timing'):
        slide._element.remove(old)


def remove_ids(slide, ids):
    sh = shapes_by_id(slide)
    for sid in ids:
        if sid in sh:
            sh[sid]._element.getparent().remove(sh[sid]._element)


def place(shape, x, y, w=None, h=None, anchor=None):
    shape.left, shape.top = Inches(x), Inches(y)
    if w is not None:
        shape.width = Inches(w)
    if h is not None:
        shape.height = Inches(h)
    if anchor:
        shape.text_frame._txBody.find(A + 'bodyPr').set('anchor', anchor)


def style_run(run, font, size, color=NAVY, bold=False, italic=False):
    run.font.name, run.font.size, run.font.bold, run.font.italic = font, Pt(size), bold, italic
    run.font.color.rgb = color


def textbox(slide, name, x, y, w, h, paras, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP):
    """paras: Liste von (Text, Schrift, Grösse, fett, kursiv)."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    rename(tb, name)
    tf = tb.text_frame
    tf.word_wrap, tf.vertical_anchor = True, anchor
    tf.margin_left = tf.margin_right = Inches(0.02)
    for k, (text, font, size, bold, italic) in enumerate(paras):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = T(text)
        style_run(r, font, size, bold=bold, italic=italic)
    return tb


def bild(slide, name, datei, x, y, w=None, h=None):
    """Bild mit feinem Rahmen in der Farbe der Vorlage."""
    pic = slide.shapes.add_picture(str(BILDER / datei), Inches(x), Inches(y),
                                   Inches(w) if w else None, Inches(h) if h else None)
    rename(pic, name)
    pic.line.color.rgb = NAVY
    pic.line.width = Pt(1.5)
    return pic


def nachweis(slide, name, text, x, y, w, align=PP_ALIGN.LEFT, farbe=NAVY):
    """Bildnachweis direkt am Bildrand (klein, kursiv)."""
    tb = textbox(slide, name, x, y, w, 0.24, [(text, SANS, 8, False, True)], align=align)
    for run in tb.text_frame.paragraphs[0].runs:
        run.font.color.rgb = farbe
    return tb


def kopie(prs, quelle):
    """Hängt eine Kopie einer Textfolie (ohne Bilder) ans Ende an."""
    neu = prs.slides.add_slide(quelle.slide_layout)
    for sh in list(neu.shapes):
        sh._element.getparent().remove(sh._element)
    for el in list(quelle.shapes._spTree)[2:]:
        neu.shapes._spTree.append(copy.deepcopy(el))
    return neu


def ordne(prs, folien):
    """Legt die Reihenfolge der Folien fest; nicht genannte Folien entfallen."""
    lst = prs.slides._sldIdLst
    el_von = {prs.part.related_part(el.rId): el for el in list(lst)}
    behalten = [el_von[f.part] for f in folien]
    for el in list(lst):
        lst.remove(el)
        if not any(el is b for b in behalten):
            prs.part.drop_rel(el.rId)
    for el in behalten:
        lst.append(el)


def slot(slide, name, x, y, text, size=22):
    """Zeichen im Rahmenfeld der Vorlage (0,81 × 0,68 Zoll, zwischen zwei kurzen Linien)."""
    return textbox(slide, name, x, y, 0.81, 0.68, [(text, SERIF, size, True, False)], anchor=MSO_ANCHOR.MIDDLE)


def portraet(name):
    """Porträt aus assets/portraets, falls vorhanden; sonst None (dann steht dort ein Buchstabe)."""
    datei = PORTRAETS / f'{name}.jpg'
    return datei if datei.exists() else None


def bildfuellung(shp, datei, fokus=0.25):
    """Füllt eine Form (Oval, Kreis) mit einem Foto, zugeschnitten auf das Seitenverhältnis der Form.
    Ist das Foto zu hoch, fällt oben nur der Anteil «fokus» des Überstands weg, damit das Gesicht bleibt."""
    from PIL import Image
    with Image.open(datei) as im:
        bw, bh = im.size
    _, rid = shp.part.get_or_add_image_part(str(datei))
    ziel, ist = shp.width / shp.height, bw / bh
    if ist > ziel:  # zu breit: links und rechts gleich viel weg
        rand = {'l': (1 - ziel / ist) / 2, 'r': (1 - ziel / ist) / 2}
    else:           # zu hoch: oben wenig, unten mehr weg
        rest = 1 - ist / ziel
        rand = {'t': rest * fokus, 'b': rest * (1 - fokus)}
    sppr = shp._element.spPr
    for tag in ('a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill'):
        for el in sppr.findall(qn(tag)):
            sppr.remove(el)
    bf = etree.Element(qn('a:blipFill'), rotWithShape='1')
    etree.SubElement(bf, qn('a:blip')).set(qn('r:embed'), rid)
    src = etree.SubElement(bf, qn('a:srcRect'))
    for k, v in rand.items():
        src.set(k, str(round(v * 100000)))
    etree.SubElement(etree.SubElement(bf, qn('a:stretch')), qn('a:fillRect'))
    sppr.find(qn('a:prstGeom')).addnext(bf)


def rund_portraet(slide, name, x, y, foto, d=0.66):
    """Rundes Porträt mitten im Rahmenfeld der Vorlage (0,81 × 0,68 Zoll) statt des Buchstabens."""
    return kreis(slide, name, x + (0.81 - d) / 2, y + (0.68 - d) / 2, d, foto)


def kreis(slide, name, x, y, d, foto):
    """Rundes Porträt mit feiner Linie; (x, y) ist die linke obere Ecke, d der Durchmesser in Zoll."""
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
    rename(shp, name)
    shp.shadow.inherit = False
    shp.line.color.rgb = NAVY
    shp.line.width = Pt(1.25)
    bildfuellung(shp, foto, fokus=0.1)  # im Kreis mehr Platz über dem Kopf
    return shp




def space_after(tf, pts):
    for p in tf._txBody.findall(A + 'p'):
        ppr = p.find(A + 'pPr')
        if ppr is None:
            ppr = etree.Element(A + 'pPr')
            p.insert(0, ppr)
        spc = ppr.find(A + 'spcAft')
        if spc is None:  # Schema-Reihenfolge: lnSpc, spcBef, spcAft, …
            spc = etree.Element(A + 'spcAft')
            prev = [c for c in ppr if c.tag in (A + 'lnSpc', A + 'spcBef')]
            if prev:
                prev[-1].addnext(spc)
            else:
                ppr.insert(0, spc)
        for c in list(spc):
            spc.remove(c)
        etree.SubElement(spc, A + 'spcPts').set('val', str(int(pts * 100)))


def zweispalter(slide, title, l_label, links, r_label, rechts, notes, l_size=14, r_size=13, label_size=14):
    """Zwei Spalten mit Überschrift und Trennlinie (Leitfrage/These, Fazit, Fragen/Antworten)."""
    fill(slide, {2340: title, 2342: (links, l_size), 2341: (rechts, r_size)}, notes)
    sh = shapes_by_id(slide)
    for sid, x in ((2342, 1.25), (2341, 5.28)):
        place(sh[sid], x, 2.15, 3.47, 2.35, anchor='t')
        space_after(sh[sid].text_frame, 10)
    for name, x, label in (('Label links', 1.33, l_label), ('Label rechts', 5.36, r_label)):
        textbox(slide, name, x, 1.72, 3.39, 0.36, [(label, SERIF, label_size, True, False)], align=PP_ALIGN.LEFT)
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(5.0), Inches(1.8), Inches(5.0), Inches(4.45))
    rename(line, 'Trennlinie')
    line.line.color.rgb, line.line.width = NAVY, Pt(1)




def staggered(slide, columns, kind='fade', step=400, dur=500):
    tl = Timeline().auto()
    for k, col in enumerate(columns):
        for spid in col:
            tl.add(kind, spid, at=k * step, dur=dur)
    set_timing(slide, tl)




prs = Presentation(STRUKTUR)
S = prs.slides
assert len(S) == 25, 'assets/folien_struktur.pptx muss 25 Folien haben.'
for slide in S:
    reset(slide)
# Zusätzliche Folien als Kopien von Vorlagenfolien (vor dem Füllen anlegen)
F_EUROPA = kopie(prs, S[I_Q2])      # Blick nach Europa (Balken)
F_Q4 = kopie(prs, S[I_Q3])          # vierte Quellenfolie
F_BILD = kopie(prs, S[I_Q3])        # Bildnachweis
F_DISKUSSION = kopie(prs, S[I_Q2])  # nur Fassung mit Diskussion: drei Fragen nach dem Fazit
F_VIDEO = kopie(prs, S[I_Q1])       # Onlinevideo «Tesla: Gegen den Strom»
F_MOTOR = kopie(prs, S[I_WARUM])    # Fassung ohne Video: Folie 6 mit drei Feldern statt Film
F_BILD_OHNE_VIDEO = kopie(prs, S[I_Q3])  # Bildnachweis der Fassung ohne Video
TITEL_PT = 24                       # Überschriften sind Kernaussagen und dürfen zweizeilig sein


def K(key):
    """Karteikarte als Sprechernotiz (scripts/karten.py)."""
    return notiz(key, T)


def farbe(shape, rgb):
    for para in shape.text_frame.paragraphs:
        for run in para.runs:
            run.font.color.rgb = rgb


# Aufbau nach Typ B (Geschichte): 1 Einstieg · 2–3 Ausgangslage und Relevanz · 4–8 Hauptteil ·
# 9–10 Belege und Auswirkungen · 11 Fazit und Diskussion · Anhang (Quellen, Bildnachweis).

# ---------- 1 Titelbild: der Stich von 1889 bildfüllend als Video, am Ende erscheint der Titel ----------
SW, SH = prs.slide_width / 914400, prs.slide_height / 914400  # Foliengrösse in Zoll


def bildfuellend(slide, name, datei):
    pic = slide.shapes.add_picture(str(datei), 0, 0, prs.slide_width, prs.slide_height)
    rename(pic, name)
    return pic


def nach_hinten(slide, *formen):
    """Legt Formen ganz nach hinten (in der angegebenen Reihenfolge), vor den Hintergrund der Vorlage."""
    tree = slide.shapes._spTree
    for k, form in enumerate(formen):
        tree.remove(form._element)
        tree.insert(2 + k, form._element)


def abdunkeln(slide, name, y=0.0, deckkraft=80000, verlauf=False):
    """Navy-Fläche ab y bis zum unteren Rand; mit verlauf=True oben durchsichtig, unten dunkel."""
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(y), prs.slide_width, prs.slide_height - Inches(y))
    rename(shp, name)
    shp.shadow.inherit = False
    shp.line.fill.background()
    sppr = shp._element.spPr
    for tag in ('a:solidFill', 'a:noFill', 'a:gradFill'):
        for el in sppr.findall(qn(tag)):
            sppr.remove(el)
    farbe_hex = '0A1A35'
    if verlauf:
        xml = (f'<a:gradFill xmlns:a="{A[1:-1]}" rotWithShape="1"><a:gsLst>'
               f'<a:gs pos="0"><a:srgbClr val="{farbe_hex}"><a:alpha val="0"/></a:srgbClr></a:gs>'
               f'<a:gs pos="50000"><a:srgbClr val="{farbe_hex}"><a:alpha val="{deckkraft * 7 // 10}"/></a:srgbClr></a:gs>'
               f'<a:gs pos="100000"><a:srgbClr val="{farbe_hex}"><a:alpha val="{deckkraft}"/></a:srgbClr></a:gs>'
               f'</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>')
    else:
        xml = (f'<a:solidFill xmlns:a="{A[1:-1]}"><a:srgbClr val="{farbe_hex}"><a:alpha val="{deckkraft}"/>'
               f'</a:srgbClr></a:solidFill>')
    sppr.find(qn('a:prstGeom')).addnext(etree.fromstring(xml))
    return shp


def sperren(shape, pt):
    """Buchstabenabstand (Sperrung) in Punkt für alle Textläufe."""
    for para in shape.text_frame.paragraphs:
        for run in para.runs:
            run.font._rPr.set('spc', str(int(pt * 100)))


s = S[I_INTRO]
remove_ids(s, (890, 891, 896))  # Titel, Untertitel und Ornamente der Vorlage; Bild und Text kommen neu
s.notes_slide.notes_text_frame.text = K('titel')
stadt1 = bildfuellend(s, '!!Stadt', ENDBILD)  # leuchtende Stadt (letztes Bild des Videos) hinter dem Video
film = s.shapes.add_movie(str(VIDEO), 0, 0, prs.slide_width, prs.slide_height,
                          poster_frame_image=str(POSTER), mime_type='video/mp4')
rename(film, 'Titelvideo')
schleier = abdunkeln(s, 'Verlauf', 2.45, deckkraft=90000, verlauf=True)
nach_hinten(s, stadt1, film, schleier)
titel = textbox(s, '!!Titel', 0.5, 3.0, SW - 1.0, 0.95, [('DER STROMKRIEG', SERIF, 50, False, False)],
                anchor=MSO_ANCHOR.MIDDLE)
sperren(titel, 6)
farbe(titel, WEISS)
unter = textbox(s, 'Untertitel', 0.5, 3.95, SW - 1.0, 0.42,
                [('Edison vs. Tesla – und die Rolle von George Westinghouse', SERIF, 18, False, True)])
farbe(unter, PAPER)
zier = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(SW / 2 - 1.6), Inches(4.5), Inches(SW / 2 + 1.6),
                              Inches(4.5))
rename(zier, 'Zierlinie')
zier.line.color.rgb, zier.line.width = PAPER, Pt(0.75)
name = textbox(s, 'Name', 0.5, 4.6, SW - 1.0, 0.3,
               [('Simon Bruder · Modul «Weltmacht USA» · Dozent: Stephan Schwarz · 10.12.2026', SANS, 11, False, False)])
farbe(name, PAPER)
quelle1 = nachweis(s, 'Bildnachweis', 'Bild: W. A. Rogers, «Harper’s Weekly», 1889 · De Agostini/Getty Images {natgeo}',
                   SW - 4.3, SH - 0.32, 4.15, PP_ALIGN.RIGHT, PAPER)
# Ein Klick: das Video läuft (11 s); wenn die Stadt leuchtet, erscheinen Verlauf und Titel
set_timing(s, Timeline().click().add('video', film.shape_id, dur=11040)
           .add('fade', schleier.shape_id, at=8600, dur=1200).add('zoom', titel.shape_id, at=9000, dur=1500)
           .add('fade', unter.shape_id, at=10000, dur=900).add('wipe_left', zier.shape_id, at=10300, dur=700)
           .add('fade', name.shape_id, at=10600, dur=900).add('fade', quelle1.shape_id, at=10600, dur=900))

# ---------- 2 Kernthese und Leitfrage (Morph: das Titelbild schrumpft in den Rahmen, der Titel wandert nach oben) ----------
s = S[I_LEITFRAGE]
fill(s, {2340: (['Nicht der berühmtere Erfinder gewann,', 'sondern das billigere System'], TITEL_PT),
         2341: (['Warum setzte sich Teslas Wechselstrom gegen Edisons Gleichstrom durch – und was zeigt das über den '
                 'Aufstieg der USA?'], 16)}, K('these'))
remove_ids(s, (2342,))
sh = shapes_by_id(s)
place(sh[2340], 0.8, 0.82, SW - 1.6, 0.85, anchor='ctr')
kicker = textbox(s, '!!Titel', 0.5, 0.56, SW - 1.0, 0.28, [('DER STROMKRIEG', SERIF, 12, False, False)],
                 anchor=MSO_ANCHOR.MIDDLE)
sperren(kicker, 3)
BILD_X, BILD_Y, BILD_W = 1.0, 1.85, 4.1
stadt2 = s.shapes.add_picture(str(ENDBILD), Inches(BILD_X), Inches(BILD_Y), Inches(BILD_W))
rename(stadt2, '!!Stadt')
stadt2.line.color.rgb, stadt2.line.width = NAVY, Pt(1.5)
nachweis(s, 'Bildnachweis', 'Bild: W. A. Rogers, «Harper’s Weekly», 1889 {natgeo}', BILD_X,
         BILD_Y + BILD_W * 9 / 16 + 0.03, BILD_W)
frage = textbox(s, 'Label Leitfrage', 5.45, 1.85, 3.6, 0.36, [('Leitfrage', SERIF, 14, True, False)], align=PP_ALIGN.LEFT)
place(sh[2341], 5.45, 2.25, 3.6, 2.0, anchor='t')
set_timing(s, Timeline().auto().add('fade', frage.shape_id, at=200, dur=500).add('fade', 2341, at=400, dur=600))


# ---------- 2 Ausgangslage: Erfinder und Geldgeber (vier Felder) ----------
def vier_felder(slide, zeichen):
    """Verbreitert die Textfelder des Vier-Felder-Layouts und setzt Zeichen oder Porträts in die Rahmenfelder.
    Gibt pro Feld (Zeichen, Name, Text) die Form-IDs zurück; die Animation setzt der Aufrufer."""
    sh = shapes_by_id(slide)
    for sid in (2434, 2430, 2435, 2432):  # linke Spalte
        place(sh[sid], 2.31, sh[sid].top / 914400, 2.7)
    for sid in (2436, 2431, 2437, 2433):  # rechte Spalte (rechtsbündig)
        place(sh[sid], 4.99, sh[sid].top / 914400, 2.7)
    felder = [(1.33, 1.86, 2434, 2430), (7.86, 1.86, 2436, 2431), (1.33, 3.44, 2435, 2432), (7.86, 3.44, 2437, 2433)]
    spalten = []
    for (x, y, titel, text), (z, size, *foto) in zip(felder, zeichen):
        if foto and foto[0]:
            form = rund_portraet(slide, {'E': '!!Edison', 'T': '!!Tesla'}.get(z, f'Porträt {z}'), x, y, foto[0])
        else:
            form = slot(slide, f'Zeichen {z}', x, y, z, size)
        spalten.append((form.shape_id, titel, text))
    return spalten


def senkrecht(slide, name, x, y1, y2):
    """Feine senkrechte Linie zwischen zwei Rahmenfeldern (Erfinder → Geldgeber)."""
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y1), Inches(x), Inches(y2))
    rename(ln, name)
    ln.line.color.rgb, ln.line.width = NAVY, Pt(1)
    return ln


s = S[I_FIRMEN]
remove_ids(s, (2450, 2455, 2458, 2467))  # Symbolbilder der Vorlage
fill(s, {
    2429: (['Hinter Edison stand Morgan,', 'hinter Tesla Westinghouse'], TITEL_PT),
    2434: ('Thomas A. Edison', 15), 2430: ('Erfinder und Unternehmer, setzt auf Gleichstrom {jonnes}', 13),
    2436: ('Nikola Tesla', 15), 2431: ('1884 sechs Monate bei Edison, dann eigener Weg mit Wechselstrom {kaick}', 13),
    2435: ('J. P. Morgan', 15), 2432: ('Bankier, finanziert Edison {jonnes}', 13),
    2437: ('George Westinghouse', 15), 2433: ('Unternehmer, kauft 1888 Teslas Patente {kaick}', 13),
}, K('erfinder'))
felder = vier_felder(s, [('E', 22, portraet('edison')), ('T', 22, portraet('tesla')), ('M', 22), ('W', 22)])
linien = [senkrecht(s, 'Linie Edison Morgan', 1.735, 2.62, 3.36), senkrecht(s, 'Linie Tesla Westinghouse', 8.265, 2.62, 3.36)]
logo = s.shapes.add_picture(str(SCHRIFTZUG), Inches(5.39), Inches(4.36), Inches(2.3))
rename(logo, 'Schriftzug Westinghouse')
tl = Timeline().auto()
for k, spalte in enumerate(felder[:2]):  # die Erfinder
    for spid in spalte:
        tl.add('fade', spid, at=k * 400, dur=500)
tl.click()                              # per Klick die Geldgeber
for ln in linien:
    tl.add('fade', ln.shape_id, dur=400)
for k, spalte in enumerate(felder[2:]):
    for spid in spalte:
        tl.add('fade', spid, at=200 + k * 400, dur=500)
tl.add('fade', logo.shape_id, at=800, dur=500)
set_timing(s, tl)

# ---------- 3 Relevanz: Grafik Weltindustrie und Kennzahl Elektromotoren ----------
s = S[I_CHART]
remove_ids(s, (4458, 4459, 4460, 4461, 4462, 4463))  # Legende der Vorlage; die Grafik beschriftet die Linien direkt
fill(s, {4456: (['Zur Zeit des Stromkriegs überholten', 'die USA Grossbritannien'], TITEL_PT),
         4457: ('Anteil an der Weltindustrieproduktion in %. Linien verbinden Stichjahre (Schätzwerte). '
                'Eigene Darstellung nach {bairoch}.', 11)}, K('grafik'))
sh = shapes_by_id(s)
pic = sh[4464]
s.part.related_part(pic._element.blipFill.find(A + 'blip').get(R_EMBED))._blob = \
    (ROOT / 'assets' / 'chart_weltindustrie_folie.png').read_bytes()
place(pic, 0.85, 1.42, 6.3, 6.3 / 7.6 * 3.0)
place(sh[4457], 0.85, 3.98, 6.3, 0.5)
zahl = textbox(s, 'Kennzahl', 7.3, 1.85, 1.9, 0.5, [('5 % → 78 %', SERIF, 24, True, False)])
zahl_text = textbox(s, 'Kennzahl Text', 7.3, 2.42, 1.9, 1.3,
                    [('Anteil der Elektromotoren an der Antriebsleistung der US-Industrie, 1899 und 1929 {devine}',
                      SANS, 11, False, False)])
set_timing(s, Timeline().auto().add('wipe_left', 4464, dur=700).add('fade', 4457, at=500, dur=500)
           .click().add('fade', zahl.shape_id, dur=500).add('fade', zahl_text.shape_id, at=200, dur=500))


# ---------- 4 Hauptteil: Schaubild Gleichstrom gegen Wechselstrom ----------
def kasten(slide, name, x, y, w, h, text, size=11):
    """Kasten im Schaubild (Kraftwerk, Trafo, Quartier, Stadt): halbtransparentes Weiss, feine Linie."""
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    rename(shp, name)
    shp.shadow.inherit = False
    shp.adjustments[0] = 0.18
    shp.fill.solid()
    shp.fill.fore_color.rgb = WEISS
    etree.SubElement(shp.fill._xPr.find(qn('a:solidFill')).find(qn('a:srgbClr')), qn('a:alpha')).set('val', '60000')
    shp.line.color.rgb, shp.line.width = NAVY, Pt(1.25)
    tf = shp.text_frame
    tf.word_wrap, tf.vertical_anchor = True, MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.03)
    tf.margin_top = tf.margin_bottom = Inches(0.01)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = T(text)
    style_run(r, SANS, size, bold=True)
    return shp


def pfeil(slide, name, x1, y, x2, breite=1.5):
    """Waagrechte Leitung mit Pfeilspitze."""
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y), Inches(x2), Inches(y))
    rename(ln, name)
    ln.line.color.rgb, ln.line.width = NAVY, Pt(breite)
    spitze = etree.SubElement(ln.line._get_or_add_ln(), qn('a:tailEnd'))
    spitze.set('type', 'triangle')
    return ln


s = S[I_SPANNUNG]
remove_ids(s, (3481,))  # Tabelle der Vorlage; an ihrer Stelle steht das Schaubild
fill(s, {3480: ('Gleichstrom war sicherer, Wechselstrom billiger', TITEL_PT)}, K('systeme'))


def bahn(name, y, titel, unter):
    return textbox(s, name, 1.58, y, 1.45, 0.62, [(titel, SERIF, 13, True, False), (unter, SANS, 11, False, True)],
                   align=PP_ALIGN.LEFT)


def klein(name, x, y, w, text):
    return textbox(s, name, x, y, w, 0.22, [(text, SANS, 9, False, True)])


def plusminus(name, x, y, text):
    return textbox(s, name, x, y, 2.95, 0.3, [(text, SANS, 12, False, False)], align=PP_ALIGN.LEFT)


DC_Y, AC_Y = 1.62, 2.92  # Oberkante der Kästen
for key, y in (('edison', DC_Y), ('tesla', AC_Y)):  # Porträts kommen per Morph von Folie 4
    if portraet(key):
        kreis(s, f'!!{key.capitalize()}', 0.95, y - 0.07, 0.55, portraet(key))
dc = [bahn('Gleichstrom', DC_Y - 0.08, 'Gleichstrom', 'Edison'),
      kasten(s, 'DC Kraftwerk', 3.05, DC_Y, 0.9, 0.42, 'Kraftwerk'),
      pfeil(s, 'DC Leitung', 3.95, DC_Y + 0.21, 4.8),
      klein('DC Spannung', 3.95, DC_Y - 0.22, 0.85, 'rund 110 V'),
      kasten(s, 'DC Quartier', 4.8, DC_Y, 1.05, 0.42, 'ein Quartier')]
dc_pm = [plusminus('DC Plus', 3.05, DC_Y + 0.52, '+ niedrige Spannung, gilt als sicher'),
         plusminus('DC Minus', 6.05, DC_Y + 0.52, '– ein Kraftwerk pro Quartier {pearl}')]
ac = [bahn('Wechselstrom', AC_Y - 0.08, 'Wechselstrom', 'Tesla und Westinghouse'),
      kasten(s, 'AC Kraftwerk', 3.05, AC_Y, 0.9, 0.42, 'Kraftwerk'),
      pfeil(s, 'AC Leitung 1', 3.95, AC_Y + 0.21, 4.2),
      kasten(s, 'AC Trafo hoch', 4.2, AC_Y, 0.85, 0.42, 'Trafo hoch'),
      pfeil(s, 'AC Leitung 2', 5.05, AC_Y + 0.21, 6.75, breite=2.25),
      klein('AC Spannung', 5.05, AC_Y - 0.22, 1.7, 'Hochspannung, 40 km {jonnes}'),
      kasten(s, 'AC Trafo tief', 6.75, AC_Y, 0.85, 0.42, 'Trafo tief'),
      pfeil(s, 'AC Leitung 3', 7.6, AC_Y + 0.21, 7.85),
      kasten(s, 'AC Stadt', 7.85, AC_Y, 1.05, 0.42, 'Stadt')]
ac_pm = [plusminus('AC Plus', 3.05, AC_Y + 0.52, '+ wenig Verlust, grosse Kraftwerke {kaick}'),
         plusminus('AC Minus', 6.05, AC_Y + 0.52, '– Hochspannung tödlich (1889) {essig}')]
merksatz = textbox(s, 'Merksatz', 0.95, 4.2, 8.1, 0.4,
                   [('Merksatz: 10-fache Spannung → 1/10 des Stroms → 1/100 des Verlusts (P = I² · R)',
                     SANS, 13, True, False)])
tl = Timeline().auto()
for k, form in enumerate(dc):
    tl.add('wipe_left', form.shape_id, at=k * 250, dur=500)
for form in dc_pm:
    tl.add('fade', form.shape_id, at=len(dc) * 250, dur=500)
tl.click()
for k, form in enumerate(ac):
    tl.add('wipe_left', form.shape_id, at=k * 200, dur=500)
for form in ac_pm:
    tl.add('fade', form.shape_id, at=len(ac) * 200, dur=500)
tl.click().add('fade', merksatz.shape_id, dur=500)
set_timing(s, tl)


# ---------- 6 Video: «Tesla: Gegen den Strom» (YouTube, als Onlinevideo eingebunden) ----------
def online_video(slide, name, x, y, w, h, url, vorschau, titel):
    """YouTube-Video wie in PowerPoint mit Einfügen → Video → Onlinevideo; spielt nur mit Internetverbindung."""
    _, rid_bild = slide.part.get_or_add_image_part(str(vorschau))
    rid_video = slide.part.relate_to(url, RT.VIDEO, is_external=True)
    html = (f'<iframe width="560" height="315" src="{url}" frameborder="0" allow="accelerometer; autoplay; '
            f'clipboard-write; encrypted-media; gyroscope; picture-in-picture" allowfullscreen></iframe>')
    xml = (f'<p:pic xmlns:p="{P[1:-1]}" xmlns:a="{A[1:-1]}" '
           f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
           f'<p:nvPicPr><p:cNvPr id="{max(shapes_by_id(slide)) + 1}" name="{name}" title="{escape(titel)}">'
           f'<a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr>'
           f'<p:cNvPicPr><a:picLocks noRot="1" noChangeAspect="1"/></p:cNvPicPr>'
           f'<p:nvPr><a:videoFile r:link="{rid_video}"/><p:extLst>'
           f'<p:ext uri="{{C809E66F-F1BF-436E-b5F7-EEA9579F0CBA}}">'
           f'<p15:webVideoPr xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" '
           f'embeddedHtml="{escape(html, {chr(34): "&quot;"})}" h="315" w="560"/></p:ext></p:extLst></p:nvPr>'
           f'</p:nvPicPr><p:blipFill><a:blip r:embed="{rid_bild}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
           f'<p:spPr><a:xfrm><a:off x="{Inches(x)}" y="{Inches(y)}"/><a:ext cx="{Inches(w)}" cy="{Inches(h)}"/></a:xfrm>'
           f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
           f'<a:ln w="19050"><a:solidFill><a:srgbClr val="0A1A35"/></a:solidFill></a:ln></p:spPr></p:pic>')
    slide.shapes._spTree.append(etree.fromstring(xml))


s = F_VIDEO
fill(s, {2340: ('Teslas Motor: Wechselstrom für die Fabrik', TITEL_PT)}, K('video'))
remove_ids(s, (2341, 2342))
sh = shapes_by_id(s)
place(sh[2340], 0.8, sh[2340].top / 914400, SW - 1.6)
VW = 5.9
online_video(s, 'Video Tesla', (SW - VW) / 2, 1.32, VW, VW * 9 / 16, YOUTUBE_EMBED, VIDEO_VORSCHAU,
             'Tesla: Gegen den Strom')
unterschrift = textbox(s, 'Videonachweis', (SW - VW) / 2, 1.32 + VW * 9 / 16 + 0.05, VW, 0.25,
                       [('Video: «Tesla: Gegen den Strom», YouTube, Ausschnitt 0:00–0:35 · läuft nur mit Internet · ', SANS, 9,
                         False, True)])
link = unterschrift.text_frame.paragraphs[0].add_run()
link.text = YOUTUBE_LINK.replace('https://', '')
style_run(link, SANS, 9, italic=True)
link.hyperlink.address = YOUTUBE_LINK


# ---------- 7 und 8 Hauptteil: Verlauf (Zeitstrahl; Jahreszahlen stehen in den Rahmenfeldern) ----------
def zeitstrahl(slide, title, spalten, notes, dy=0.25):
    """Vier Stationen; dy schiebt den Zeitstrahl nach unten (Platz für ein Bild über einer Station)."""
    remove_ids(slide, (4403, 4386, 4394, 4391))  # Symbolbilder der Vorlage
    ids = [(4368, 4361, 4362, 4371), (4370, 4365, 4366, 4374), (4367, 4359, 4360, 4377), (4369, 4363, 4364, 4380)]
    mapping = {4358: (title, TITEL_PT)}
    for (jahr, label, text, _), (j, l, t) in zip(ids, spalten):
        mapping.update({jahr: (j, 17), label: (l, 13), text: (t, 13)})
    fill(slide, mapping, notes)
    sh = shapes_by_id(slide)
    for jahr, label, text, rahmen in ids:
        place(sh[rahmen], sh[rahmen].left / 914400, 2.0 + dy)
        place(sh[jahr], sh[jahr].left / 914400, 2.135 + dy, anchor='ctr')
        place(sh[label], sh[label].left / 914400, 2.92 + dy)
        place(sh[text], sh[text].left / 914400, 3.36 + dy, h=1.05, anchor='t')
    for p_id in (4383, 4384, 4385):
        sh[p_id].top = Inches(2.34 + dy)
    return [[j, l, t] for j, l, t, _ in ids], sh[ids[-1][3]]


spalten, rahmen_1890 = zeitstrahl(S[I_V1], ['1882–1890: Aus Edisons Mitarbeiter', 'wurde ein Rivale'], [
    ('1882', 'Pearl Street', 'Edisons Gleichstrom-Kraftwerk in New York: 85 Kunden, 400 Lampen {pearl}'),
    ('1884', 'Tesla bei Edison', 'sechs Monate in Edisons Firma, dann trennen sie sich {kaick}'),
    ('1888', 'Teslas Patente', 'Westinghouse kauft Teslas Patente; Brown startet die Kampagne {kaick,hughes58}'),
    ('1890', 'Elektrischer Stuhl', 'erste Hinrichtung in Auburn: «Wechselstrom tötet» {essig,hughes58}'),
], K('verlauf1'))
mitte = (rahmen_1890.left + rahmen_1890.width / 2) / 914400
STUHL_H = 0.98
stuhl = bild(S[I_V1], 'Bild Stuhl', 'elektrischer_stuhl_1890.jpg', mitte - STUHL_H * 515 / 720 / 2, 2.25 - STUHL_H - 0.06,
             h=STUHL_H)
stuhl_nachweis = nachweis(S[I_V1], 'Bildnachweis', 'Bild 1890: Granger/Cordon Press {natgeo}', 5.3, 4.72, 3.75,
                          PP_ALIGN.RIGHT)
spalten[-1].append(stuhl.shape_id)
staggered(S[I_V1], spalten, kind='wipe_left', step=350, dur=500)
spalten, _ = zeitstrahl(S[I_V2], ['1891–1896: Teslas Wechselstrom', 'setzte sich durch'], [
    ('1891', 'Lizenzverzicht', 'Westinghouse in Finanznot; Tesla verzichtet auf seine Gebühren {carlson}'),
    ('1892', 'General Electric', 'Edisons Firma geht in GE auf; auch GE setzt auf Wechselstrom {jonnes}'),
    ('1893', 'Chicago', 'Teslas System versorgt die Weltausstellung {kaick}'),
    ('1896', 'Niagara–Buffalo', 'Teslas System bringt Strom über rund 40 km {kaick,jonnes}'),
], K('verlauf2'))
# Morph: Der Zeitstrahl rollt weiter. Jede Folie enthält auch die Stationen der anderen, ausserhalb des Bildes.
ROLLEN = 10.0  # Zoll
STATIONEN = [(4368, 4361, 4362, 4371), (4370, 4365, 4366, 4374), (4367, 4359, 4360, 4377), (4369, 4363, 4364, 4380)]


def zeitstrahl_formen(slide, kennung):
    """Benennt Stationen und Pfeile eines Zeitstrahls eindeutig («!!A1 Jahr» …) und gibt die Formen zurück."""
    sh = shapes_by_id(slide)
    formen = []
    for k, ids in enumerate(STATIONEN, 1):
        for teil, sid in zip(('Jahr', 'Titel', 'Text', 'Rahmen'), ids):
            rename(sh[sid], f'!!{kennung}{k} {teil}')
            formen.append(sh[sid])
    for k, sid in enumerate((4383, 4384, 4385), 1):
        rename(sh[sid], f'!!{kennung} Pfeil {k}')
        formen.append(sh[sid])
    return formen


def klon(form, ziel, dx):
    """Kopie einer Form ohne Bild auf einer anderen Folie, um dx Zoll verschoben; der Name bleibt (für Morph)."""
    el = copy.deepcopy(form._element)
    el.xpath('./*[1]/p:cNvPr')[0].set('id', str(max(shapes_by_id(ziel)) + 1))
    ziel.shapes._spTree.append(el)
    neu = next(sp for sp in ziel.shapes if sp._element is el)
    neu.left = neu.left + Inches(dx)
    return neu


formen_a, formen_b = zeitstrahl_formen(S[I_V1], 'A'), zeitstrahl_formen(S[I_V2], 'B')
for form in formen_b:
    klon(form, S[I_V1], ROLLEN)
for form in formen_a:
    klon(form, S[I_V2], -ROLLEN)
rename(stuhl, '!!Stuhl')
rename(stuhl_nachweis, '!!Stuhl Nachweis')
bild(S[I_V2], '!!Stuhl', 'elektrischer_stuhl_1890.jpg', stuhl.left / 914400 - ROLLEN, stuhl.top / 914400, h=STUHL_H)
klon(stuhl_nachweis, S[I_V2], -ROLLEN)


# ---------- 7 Hauptteil: Gründe (drei Spalten) ----------
def drei_spalten(slide, title, spalten, notes, zeichen=('1', '2', '3'), groesse=24, text_size=14):
    """Drei Spalten mit Zeichen (Ziffern oder Kürzel) in den Rahmenfeldern."""
    remove_ids(slide, (2394, 2399, 2400))  # Symbolbilder der Vorlage
    mapping = {2378: title}
    for (titel, text), (t, d) in zip(((2382, 2379), (2383, 2380), (2384, 2381)), spalten):
        mapping.update({titel: (t, 15), text: (d, text_size)})
    fill(slide, mapping, notes)
    cols = []
    for k, (x, titel, text) in enumerate(((1.81, 2382, 2379), (4.59, 2383, 2380), (7.38, 2384, 2381))):
        cols.append((slot(slide, f'Zeichen {zeichen[k]}', x, 2.0, zeichen[k], groesse).shape_id, titel, text))
    staggered(slide, cols, kind='fade', step=450, dur=400)


drei_spalten(S[I_WARUM], (['Kosten und Kapital entschieden –', 'die Kampagne verpuffte'], TITEL_PT), [
    ('Kosten', 'Hohe Spannung, wenig Verlust: wenige grosse Kraftwerke {jonnes}'),
    ('Kapital', 'Gilded Age: Westinghouse und Morgan investieren; 1892 entsteht GE {kaick,jonnes}'),
    ('Kampagne', 'Ignoriert, bestritten, mit besserer Technik widerlegt {cole}'),
], K('warum'))

# ---------- 6 in der Fassung ohne Video: Teslas Motor in drei Feldern (gleiche Aussage, gleiche Zeit) ----------
drei_spalten(F_MOTOR, ('Teslas Motor: Wechselstrom für die Fabrik', TITEL_PT), [
    ('Drehfeld', 'Zeitlich versetzte Wechselströme erzeugen ein drehendes Magnetfeld'),
    ('Motor', 'Das Feld nimmt den Läufer mit: Teslas Drehfeldmotor, Patente 1888 {kaick}'),
    ('Fabrik', 'Wechselstrom treibt nun Maschinen an, nicht nur Lampen {kaick}'),
], K('motor'))

# ---------- 8 Hauptteil: Blick nach Europa (Länge der Übertragung als Balken) ----------
s = F_EUROPA
fill(s, {2340: (['Wechselstrom war keine rein', 'amerikanische Erfindung'], TITEL_PT),
         2342: (['Transformator: Gaulard und Gibbs; Westinghouse kauft die US-Rechte {jonnes}.',
                 'Drehfeld: Galileo Ferraris in Turin, zur selben Zeit wie Tesla {carlson}.'], 13)}, K('europa'))
remove_ids(s, (2341,))
sh = shapes_by_id(s)
place(sh[2342], 1.0, 3.88, 8.0, 0.7, anchor='t')
space_after(sh[2342].text_frame, 4)
X0, PRO_KM = 3.6, 4.4 / 175  # Balken beginnen bei X0; 175 km = 4,4 Zoll
reihen = []
for k, (jahr_ort, art, km, wert) in enumerate((
        ('1882 · Pearl Street', 'Gleichstrom, Edison', None, 'ein Quartier {pearl}'),
        ('1891 · Lauffen–Frankfurt', 'Drehstrom, Oerlikon und AEG', 175, '175 km {steig}'),
        ('1896 · Niagara–Buffalo', 'Wechselstrom, Westinghouse', 40, '40 km {jonnes}'))):
    y = 1.55 + k * 0.7
    marke = textbox(s, f'Ort {k + 1}', 0.95, y, 2.55, 0.55,
                    [(jahr_ort, SERIF, 12, True, False), (art, SANS, 10, False, True)], align=PP_ALIGN.LEFT)
    breite = km * PRO_KM if km else 0.06
    balken = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(X0), Inches(y + 0.1), Inches(breite), Inches(0.32))
    rename(balken, f'Balken {k + 1}')
    balken.shadow.inherit = False
    balken.fill.solid()
    balken.fill.fore_color.rgb = NAVY
    balken.line.fill.background()
    zahl = textbox(s, f'Wert {k + 1}', X0 + breite + 0.08, y + 0.1, 1.6, 0.32, [(wert, SANS, 12, True, False)],
                   align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)
    reihen.append([marke.shape_id, balken.shape_id, zahl.shape_id])
textbox(s, 'Achse', X0, 3.55, 4.4, 0.22, [('Länge der Leitung', SANS, 9, False, True)], align=PP_ALIGN.LEFT)
tl = Timeline().auto()
for k, (marke, balken, zahl) in enumerate(reihen):
    tl.add('fade', marke, at=k * 500, dur=400).add('wipe_left', balken, at=k * 500, dur=600)
    tl.add('fade', zahl, at=k * 500 + 400, dur=400)
tl.click().add('fade', 2342, dur=500)
set_timing(s, tl)

# ---------- 9 Belege: Mythen, links die Karikatur von 1880 ----------
s = S[I_MYTHEN]
fill(s, {4469: ('Mythen machen den Stromkrieg zum Duell', TITEL_PT)}, K('mythen'))
sh = shapes_by_id(s)
place(sh[4469], 0.8, sh[4469].top / 914400, 8.4)  # Titelfeld der Vorlage ist schmaler als auf den anderen Folien
karikatur = bild(s, 'Bild Karikatur', 'karikatur_edison_brush.jpg', 0.95, 1.5, w=3.0)
legende = textbox(s, 'Legende', 0.95, 3.82, 3.0, 0.5,
                  [('1880: Edison (links) gegen Brush. 1892 landen beide Firmen in General Electric {ech}.',
                    SANS, 11, False, False)], align=PP_ALIGN.LEFT)
nachweis(s, 'Bildnachweis', 'Bild: Currier & Ives, 1880 {met} · MPI/Getty Images {natgeo}', 0.95, 4.36, 3.0)
for sid, y, rows in (
    (4470, 1.45, [['Mythos: Edison tötete einen Elefanten {abb}'],
                  ['Befund: Tierversuche machte Brown; Topsy starb 1903, ohne Edison {hughes58,topsy}']]),
    (4471, 2.6, [['Mythos: Edison prellte Tesla um 50’000 Dollar'],
                 ['Befund: Tesla selbst nennt 1919 «den Manager», nicht Edison {tesla19}']]),
    (4472, 3.7, [['Mythos: Tesla erfand den Wechselstrom allein'],
                 ['Befund: Transformator aus Europa, Drehfeld zeitgleich bei Ferraris {jonnes,carlson}']]),
):
    tbl = sh[sid].table
    fill_table(tbl, rows, size=[11, 11])
    for col in tbl.columns:
        col.width = Inches(4.85 / len(tbl.columns))
    for row, hoehe in zip(tbl.rows, (0.32, 0.5)):  # Mythos einzeilig, Befund bis zu zwei Zeilen
        row.height = Inches(hoehe)
    sh[sid].left, sh[sid].top, sh[sid].width, sh[sid].height = Inches(4.2), Inches(y), Inches(4.85), Inches(0.82)
set_timing(s, Timeline().auto().add('fade', karikatur.shape_id, dur=500).add('fade', legende.shape_id, at=300, dur=500)
           .click().add('fade', 4470, dur=500).click().add('fade', 4471, dur=500).click().add('fade', 4472, dur=500))

# ---------- 10 Auswirkungen: Und heute? ----------
s = S[I_HEUTE]
remove_ids(s, (2450, 2455, 2458, 2467))
fill(s, {
    2429: (['Wechselstrom prägt die Steckdose,', 'Gleichstrom kehrt zurück'], TITEL_PT),
    2434: ('Steckdose', 14), 2430: ('USA 120 V / 60 Hz, Schweiz 230 V / 50 Hz {iec}', 13),
    2436: ('Gleichstrom zurück', 14), 2431: ('Akkus, E-Autos, HGÜ-Leitungen; SuedLink ab 2028 {gotland,bnetza}', 13),
    2435: ('Tesla als Name', 14), 2432: ('Einheit seit 1960, Autohersteller, Ladestecker-Norm {kaick,nacs}', 13),
    2437: ('Edison bis 2007', 14), 2433: ('Con Edison schaltet in Manhattan den letzten Gleichstrom ab {lee}', 13),
}, K('heute'))
staggered(s, vier_felder(s, [('AC', 18), ('DC', 18), ('T', 22), ('NY', 18)]), kind='fade', step=400, dur=400)

# ---------- 12 Fazit: beide Teile der Leitfrage, vor der leuchtenden Stadt ----------
FAZIT_FOLIE = s = S[I_FAZIT]
zweispalter(s, (['Gewonnen hat das billigere System', 'mit dem stärkeren Geldgeber'], TITEL_PT),
            'Warum Teslas System gewann',
            ['Wechselstrom war über weite Strecken billiger.',
             'Edisons Sorge war echt, aber Kosten und Kapital entschieden.'],
            'Was das über die USA zeigt',
            ['Billiger Strom und Grosskonzerne trugen den Aufstieg zur Industriemacht.',
             'Standards bleiben lange: 230 V und 120 V bis heute {david92}.'],
            K('fazit'), l_size=15, r_size=15, label_size=14)
danke = textbox(s, 'Danke', 1.25, 4.55, 7.5, 0.3, [('Danke – Fragen?', SERIF, 13, False, True)])
# Der Rahmen schliesst sich: die leuchtende Stadt von 1889 als abgedunkelter Hintergrund, helle Schrift
nach_hinten(s, bildfuellend(s, 'Stadt 1889', ENDBILD), abdunkeln(s, 'Abdunklung', deckkraft=80000))
sh = shapes_by_id(s)
for sid in (2340, 2341, 2342):
    farbe(sh[sid], WEISS)
for form in s.shapes:
    if form.name in ('Label links', 'Label rechts', 'Danke'):
        farbe(form, PAPER)
    elif form.name == 'Trennlinie':
        form.line.color.rgb = PAPER
set_timing(s, Timeline().auto().add('fade', 2342, dur=500, para=0).add('fade', 2342, at=500, dur=500, para=1)
           .click().add('fade', 2341, dur=500, para=0).add('fade', 2341, at=400, dur=500, para=1)
           .add('fade', danke.shape_id, at=1200, dur=600))

# ---------- Nur in der Fassung mit Diskussion (vorbereitet, nicht geplant): drei Fragen nach dem Fazit ----------
s = F_DISKUSSION
zweispalter(s, ('Was lehrt der Stromkrieg heute?', TITEL_PT), 'Drei Fragen',
            ['1  Angst als Werbung: Wo wird heute mit Angst geworben?',
             '2  Tesla als Kultfigur: Woher kommt das Bild vom verkannten Genie?',
             '3  Standardkriege heute: Gewinnt die bessere Technik oder die stärkere Firma?'],
            'Mögliche Antworten',
            ['1  Angst wirkt kurz; Nutzen und Kosten entscheiden {cole}.',
             '2  Die Heldengeschichte bleibt hängen; die Quellen sind nüchterner {tesla19}.',
             '3  Oft gewinnt, wer Partner und Kapital hat; Standards bleiben lange {david92}.'],
            '\n\n'.join(K(k) for k in ('frage1', 'frage2', 'frage3')), l_size=14, r_size=14, label_size=14)
tl = Timeline().auto().add('fade', 2342, dur=600)
for k in range(3):
    tl.click().add('fade', 2341, dur=500, para=k)
set_timing(s, tl)


# ---------- Anhang: Quellen (Nummern wie im Handout) und Bildnachweis ----------
eintraege = [f'[{nr}] {text}' for nr, text in Z.eintraege()]
QUELLENFOLIEN = (S[I_Q1], S[I_Q2], S[I_Q3], F_Q4)
PRO_FOLIE = -(-len(eintraege) // len(QUELLENFOLIEN))  # 26 Quellen: 7 pro Folie
assert PRO_FOLIE <= 7, 'Zu viele Quellen: eine weitere Quellenfolie anlegen.'


def spalten_teilen(teil):
    """Teilt die Einträge einer Folie so auf zwei Spalten auf, dass beide etwa gleich viel Text haben."""
    if len(teil) < 2:
        return len(teil)
    return min(range(1, len(teil)),
               key=lambda i: max(sum(map(len, teil[:i])), sum(map(len, teil[i:]))))


for k, s in enumerate(QUELLENFOLIEN):
    teil = eintraege[PRO_FOLIE * k:PRO_FOLIE * (k + 1)]
    links = spalten_teilen(teil)
    fill(s, {2340: (f'Alle {len(eintraege)} Belege im IEEE-Format ({k + 1}/{len(QUELLENFOLIEN)})', TITEL_PT)},
         'Anhang – nur bei Nachfragen zeigen. Vollständige Liste im IEEE-Format; die Nummern sind dieselben wie im Handout.')
    sh = shapes_by_id(s)
    for sid, x, zeilen in ((2342, 1.25, teil[:links]), (2341, 5.28, teil[links:])):
        set_paras(sh[sid].text_frame, zeilen or [''], 9.5 if PRO_FOLIE <= 6 else 9, rich=True)
        place(sh[sid], x, 1.6, 3.47, 3.3, anchor='t')
        space_after(sh[sid].text_frame, 5)
    textbox(s, 'Hinweis', 1.25, 1.24, 7.5, 0.3, [('Nummern wie im Handout', SANS, 11, False, True)])
PORTRAETS_TEXT = ''
if portraet('edison') or portraet('tesla'):  # Fotos nur mit Nachweis (Fotograf, Jahr, Fundort)
    nachweis_datei = PORTRAETS / 'nachweis.json'
    assert nachweis_datei.exists(), 'Porträts ohne assets/portraets/nachweis.json: Bildnachweis ergänzen.'
    PORTRAETS_TEXT = ' Porträts: ' + '; '.join(json.loads(nachweis_datei.read_text(encoding='utf-8')).values()) + '.'


def bildnachweis(s, mit_video):
    """Letzte Folie: Herkunft aller Bilder; ohne Video entfällt die Zeile zu YouTube."""
    fill(s, {2340: ('Bildnachweis: Herkunft aller Bilder', TITEL_PT)}, 'Anhang – nur bei Nachfragen zeigen.')
    sh = shapes_by_id(s)
    stich = ('Folien 1, 2, 6 und 13: William Allen Rogers, Stich für «Harper’s Weekly», 1889; De Agostini/Getty Images, '
             'aus {natgeo}. Kamerafahrt, Abdunkeln und Aufleuchten im Video sowie das Vorschaubild auf Folie 6: eigene '
             'Bearbeitung.' if mit_video else
             'Folien 1, 2 und 13: William Allen Rogers, Stich für «Harper’s Weekly», 1889; De Agostini/Getty Images, '
             'aus {natgeo}. Kamerafahrt, Abdunkeln und Aufleuchten im Video: eigene Bearbeitung.')
    rechts = (['Folie 6: Video «Tesla: Gegen den Strom», YouTube: ' + YOUTUBE_LINK + '.'] if mit_video else [])
    rechts += ['Folie 7: Auburn 1890, kolorierte Illustration; Granger/Cordon Press, aus {natgeo}.',
               'Folie 11: Currier & Ives, «The Electric Light», Lithografie, 1880 {met}; MPI/Getty Images, aus '
               '{natgeo}.']
    for sid, x, zeilen in (
        (2342, 1.25, [stich,
                      'Folie 3: Grafik zur Weltindustrie, eigene Darstellung nach {bairoch}.',
                      'Folien 4 und 5:' + PORTRAETS_TEXT + ' Schriftzug der Westinghouse Electric Company (spätes '
                      '19. Jahrhundert): logos-world.net.']),
        (2341, 5.28, rechts),
    ):
        set_paras(sh[sid].text_frame, zeilen, 11, rich=True)
        place(sh[sid], x, 1.64, 3.47, 3.2, anchor='t')
        space_after(sh[sid].text_frame, 8)
    textbox(s, 'Hinweis', 1.25, 1.24, 7.5, 0.3,
            [('Bilder nur für den Unterricht; die Rechte liegen bei Agenturen, Archiven und Westinghouse', SANS, 11,
              False, True)])


bildnachweis(F_BILD, mit_video=True)
bildnachweis(F_BILD_OHNE_VIDEO, mit_video=False)

# ---------- Übergänge: kreativ, aber jeder mit Bedeutung ----------
# Aus Schwarz ins Titelbild; Morph, wo etwas weitergeht (Titelbild → These, Porträts → Systeme, Zeitstrahl);
# Galerie für die Porträts, Schwenken für Ortswechsel, Aufdecken für die Mythen; zum Fazit wieder durch Schwarz.
for folie, art, dauer in (
        (S[I_INTRO], 'fade_schwarz', 1500), (S[I_LEITFRAGE], 'morph', 1500), (S[I_CHART], 'fade', 700),
        (S[I_FIRMEN], 'galerie', 1200), (S[I_SPANNUNG], 'morph', 1200), (F_VIDEO, 'fade_schwarz', 1000),
        (F_MOTOR, 'fade_schwarz', 1000),
        (S[I_V1], 'schwenken', 1000),
        (S[I_V2], 'morph', 1400), (S[I_WARUM], 'fade', 700), (F_EUROPA, 'schwenken', 1000),
        (S[I_MYTHEN], 'aufdecken', 1000), (S[I_HEUTE], 'fade', 700), (FAZIT_FOLIE, 'fade_schwarz', 1000),
        (F_DISKUSSION, 'fade_schwarz', 1000)):
    set_transition(folie, art, dauer)
for folie in (*QUELLENFOLIEN, F_BILD, F_BILD_OHNE_VIDEO):
    set_transition(folie, 'fade', 400)

# ---------- Aufräumen ----------
for slide in S:  # Die Vorlage nennt an einzelnen Stellen die ältere Schrift «Source Sans Pro».
    for el in slide._element.iter(A + 'latin', A + 'ea', A + 'cs', A + 'sym'):
        if el.get('typeface') == 'Source Sans Pro':
            el.set('typeface', SANS)
prs.core_properties.title = 'Der Stromkrieg – Edison vs. Tesla und die Rolle von George Westinghouse'
prs.core_properties.author = 'Simon Bruder'

HAUPTTEIL = [S[I_INTRO], S[I_LEITFRAGE], S[I_CHART], S[I_FIRMEN], S[I_SPANNUNG], F_VIDEO, S[I_V1], S[I_V2],
             S[I_WARUM], F_EUROPA, S[I_MYTHEN], S[I_HEUTE], FAZIT_FOLIE]
ANHANG = [*QUELLENFOLIEN, F_BILD]
OHNE_VIDEO = [F_MOTOR if f is F_VIDEO else f for f in HAUPTTEIL] + [*QUELLENFOLIEN, F_BILD_OHNE_VIDEO]
ordne(prs, HAUPTTEIL + [F_DISKUSSION] + ANHANG + [F_MOTOR, F_BILD_OHNE_VIDEO])  # alle Folien aller Fassungen


def speichern(folien, ziel):
    """Speichert nur diese Folien in dieser Reihenfolge; danach sind wieder alle da (für die nächste Fassung)."""
    lst = prs.slides._sldIdLst
    alle = [(el, prs.part.related_part(el.rId)) for el in lst]
    teile = [f.part for f in folien]
    for el, part in alle:
        lst.remove(el)
        if part not in teile:
            prs.part.drop_rel(el.rId)  # sonst bliebe die Folie unsichtbar in der Datei
    el_von = {part: el for el, part in alle}
    for part in teile:
        lst.append(el_von[part])
    prs.save(ziel)
    print('OK', ziel, len(prs.slides), 'Folien')
    for el in list(lst):
        lst.remove(el)
    for el, part in alle:
        el.set(qn('r:id'), prs.part.relate_to(part, RT.SLIDE))
        lst.append(el)


speichern(HAUPTTEIL + [F_DISKUSSION] + ANHANG, OUT_MIT)
speichern(HAUPTTEIL + ANHANG, OUT_OHNE)        # Hauptfassung
speichern(OHNE_VIDEO, OUT_OHNE_VIDEO)          # gleiche Folien, aber Folie 6 ohne Film
