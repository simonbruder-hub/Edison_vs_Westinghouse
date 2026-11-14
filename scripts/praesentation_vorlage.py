"""Füllt die Folienstruktur mit dem Referat und erzeugt zwei Fassungen: mit und ohne Diskussionsfragen.

Eingabe:  assets/folien_struktur.pptx (25 Folien aus der Slidesgo-Vorlage «Reconstruction Era and the Gilded Age»),
          die Bilder aus latex/handout/bilder und das Titelvideo (scripts/titelvideo.py)
Ausgabe:  abgabe/Praesentation_Stromkrieg_Bruder.pptx und …_mit_Diskussion.pptx
Aufruf:   python3 scripts/praesentation_vorlage.py
Sprechernotizen: die Karteikarten aus scripts/karten.py.
Aufbau nach Typ B (Geschichte): 11 Folien mit Kernaussagen als Überschriften, danach der Anhang. Übergänge nur
Verblassen (Themenwechsel) und Schieben (Abfolgen), 0,4–0,6 Sekunden. Beide Fassungen haben dieselben Folien;
in der Fassung mit Diskussion stehen auf Folie 11 drei Fragen statt einer.

Quellen: Markup {schluessel} wird zu [n]. Die Nummern folgen der ersten Nennung im Handout
(latex/handout/main.tex). Eine Quelle, die im Handout fehlt, bricht den Lauf ab.
"""
import copy
import json
import re

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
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
BILDER = ROOT / 'latex' / 'handout' / 'bilder'
PORTRAETS = ROOT / 'assets' / 'portraets'  # edison.jpg, tesla.jpg und nachweis.json (gemeinfreie Fotos)
VIDEO, POSTER = ROOT / 'assets' / 'titelvideo.mp4', ROOT / 'assets' / 'titelvideo_poster.jpg'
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
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + (0.81 - d) / 2), Inches(y + (0.68 - d) / 2),
                                 Inches(d), Inches(d))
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

# ---------- 1 Einstieg: Bild von 1889 als kurzes Video, darunter Kernthese und Leitfrage ----------
s = S[I_INTRO]
remove_ids(s, (896,))  # Ornamente der Vorlage; das Bild füllt den inneren Rahmen
fill(s, {891: ('Der Stromkrieg · Edison vs. Tesla – und die Rolle von George Westinghouse', 13),
         890: ('Nicht der berühmtere Erfinder gewann, sondern das billigere System', TITEL_PT)}, K('einstieg'))
BX, BY, BW, BH = 0.52, 0.489, 8.96, 4.647  # Bildfläche im inneren Rahmen (Seitenverhältnis des Videos)
BAND = 3.22
film = s.shapes.add_movie(str(VIDEO), Inches(BX), Inches(BY), Inches(BW), Inches(BH),
                          poster_frame_image=str(POSTER), mime_type='video/mp4')
rename(film, 'Titelvideo')
band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(BX), Inches(BAND), Inches(BW), Inches(BY + BH - BAND))
rename(band, 'Titelband')
band.shadow.inherit = False
band.fill.solid()
band.fill.fore_color.rgb = NAVY
etree.SubElement(band.fill._xPr.find(qn('a:solidFill')).find(qn('a:srgbClr')), qn('a:alpha')).set('val', '82000')
band.line.fill.background()
tree = s.shapes._spTree
for k, el in enumerate((film._element, band._element)):  # nach hinten: Video, Band, darüber die Texte
    tree.remove(el)
    tree.insert(2 + k, el)
sh = shapes_by_id(s)
rename(sh[890], 'Kernthese')
rename(sh[891], 'Dachzeile')
place(sh[891], 0.9, BAND + 0.08, 8.2, 0.3, anchor='ctr')
place(sh[890], 0.9, BAND + 0.38, 8.2, 0.84, anchor='ctr')
farbe(sh[890], WEISS)
farbe(sh[891], PAPER)
leitfrage = textbox(s, 'Leitfrage', 0.9, BAND + 1.22, 8.2, 0.28,
                    [('Leitfrage: Warum setzte sich Teslas Wechselstrom durch – und was zeigt das über den Aufstieg '
                      'der USA?', SANS, 11, False, True)])
farbe(leitfrage, PAPER)
name = textbox(s, 'Name', 0.9, BAND + 1.56, 4.9, 0.24,
               [('Simon Bruder · Modul «Weltmacht USA» · Dozent: Stephan Schwarz · 10.12.2026', SANS, 10, False, False)],
               align=PP_ALIGN.LEFT)
farbe(name, PAPER)
nachweis(s, 'Bildnachweis', 'Bild: W. A. Rogers, «Harper’s Weekly», 1889 · De Agostini/Getty Images {natgeo}',
         5.6, BAND + 1.57, 3.8, PP_ALIGN.RIGHT, PAPER)
set_timing(s, Timeline().click().add('video', film.shape_id, dur=11040)
           .click().add('fade', 890, dur=500).add('fade', leitfrage.shape_id, at=200, dur=500))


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
            form = rund_portraet(slide, f'Porträt {z}', x, y, foto[0])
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
    return textbox(s, name, 0.95, y, 1.6, 0.6, [(titel, SERIF, 14, True, False), (unter, SANS, 11, False, True)],
                   align=PP_ALIGN.LEFT)


def klein(name, x, y, w, text):
    return textbox(s, name, x, y, w, 0.22, [(text, SANS, 9, False, True)])


def plusminus(name, x, y, text):
    return textbox(s, name, x, y, 3.25, 0.3, [(text, SANS, 12, False, False)], align=PP_ALIGN.LEFT)


DC_Y, AC_Y = 1.62, 2.92  # Oberkante der Kästen
dc = [bahn('Gleichstrom', DC_Y - 0.06, 'Gleichstrom', 'Edison'),
      kasten(s, 'DC Kraftwerk', 2.6, DC_Y, 0.9, 0.42, 'Kraftwerk'),
      pfeil(s, 'DC Leitung', 3.5, DC_Y + 0.21, 4.35),
      klein('DC Spannung', 3.5, DC_Y - 0.22, 0.85, 'rund 110 V'),
      kasten(s, 'DC Quartier', 4.35, DC_Y, 1.05, 0.42, 'ein Quartier')]
dc_pm = [plusminus('DC Plus', 2.6, DC_Y + 0.52, '+ niedrige Spannung, gilt als sicher'),
         plusminus('DC Minus', 5.85, DC_Y + 0.52, '– ein Kraftwerk pro Quartier, viel Kupfer {pearl}')]
ac = [bahn('Wechselstrom', AC_Y - 0.06, 'Wechselstrom', 'Tesla und Westinghouse'),
      kasten(s, 'AC Kraftwerk', 2.6, AC_Y, 0.9, 0.42, 'Kraftwerk'),
      pfeil(s, 'AC Leitung 1', 3.5, AC_Y + 0.21, 3.75),
      kasten(s, 'AC Trafo hoch', 3.75, AC_Y, 0.85, 0.42, 'Trafo hoch'),
      pfeil(s, 'AC Leitung 2', 4.6, AC_Y + 0.21, 6.75, breite=2.25),
      klein('AC Spannung', 4.6, AC_Y - 0.22, 2.15, 'Hochspannung · rund 40 km {jonnes}'),
      kasten(s, 'AC Trafo tief', 6.75, AC_Y, 0.85, 0.42, 'Trafo tief'),
      pfeil(s, 'AC Leitung 3', 7.6, AC_Y + 0.21, 7.85),
      kasten(s, 'AC Stadt', 7.85, AC_Y, 1.05, 0.42, 'Stadt')]
ac_pm = [plusminus('AC Plus', 2.6, AC_Y + 0.52, '+ wenig Verlust, grosse Kraftwerke {kaick}'),
         plusminus('AC Minus', 5.85, AC_Y + 0.52, '– Hochspannung lebensgefährlich (1889) {essig}')]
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


# ---------- 5 und 6 Hauptteil: Verlauf (Zeitstrahl; Jahreszahlen stehen in den Rahmenfeldern) ----------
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
nachweis(S[I_V1], 'Bildnachweis', 'Bild 1890: Granger/Cordon Press {natgeo}', 5.3, 4.72, 3.75, PP_ALIGN.RIGHT)
spalten[-1].append(stuhl.shape_id)
staggered(S[I_V1], spalten, kind='wipe_left', step=350, dur=500)
spalten, _ = zeitstrahl(S[I_V2], ['1891–1896: Teslas Wechselstrom', 'setzte sich durch'], [
    ('1891', 'Lizenzverzicht', 'Westinghouse in Finanznot; Tesla verzichtet auf seine Gebühren {carlson}'),
    ('1892', 'General Electric', 'Edisons Firma geht in GE auf; auch GE setzt auf Wechselstrom {jonnes}'),
    ('1893', 'Chicago', 'Teslas System versorgt die Weltausstellung {kaick}'),
    ('1896', 'Niagara–Buffalo', 'Teslas System bringt Strom über rund 40 km {kaick,jonnes}'),
], K('verlauf2'))
staggered(S[I_V2], spalten, kind='wipe_left', step=350, dur=500)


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

# ---------- 11 Fazit und Diskussion (Fassung mit Diskussion: drei Fragen, sonst eine) ----------
FAZIT_FOLIE = s = S[I_FAZIT]
FAZIT = ['1  Wechselstrom war über weite Strecken billiger.',
         '2  Edisons Sorge war echt, aber Kosten und Kapital entschieden.',
         '3  Billiger Strom und Grosskonzerne trugen den Aufstieg der USA.']
FRAGEN_MIT = ['1  Angst als Werbung: Wo wird heute mit Angst geworben?',
              '2  Tesla als Kultfigur: Woher kommt das Bild vom verkannten Genie?',
              '3  Standardkriege heute: Gewinnt die bessere Technik oder die stärkere Firma?']
FRAGEN_OHNE = ['Welcher Standardkrieg läuft heute – und entscheidet wieder das Geld?',
               'Zum Beispiel: Ladestecker für E-Autos {nacs}']
zweispalter(s, (['Gewonnen hat das billigere System', 'mit dem stärkeren Geldgeber'], TITEL_PT), 'Fazit', FAZIT,
            'Zur Diskussion', FRAGEN_MIT, K('fazit'), l_size=15, r_size=14, label_size=14)
danke = textbox(s, 'Danke', 1.25, 4.55, 7.5, 0.3, [('Danke – Fragen?', SERIF, 13, False, True)])


def fazit_fragen(fragen, notizen):
    """Setzt die rechte Spalte, die Zeitleiste und die Notizen der Fazitfolie."""
    set_paras(shapes_by_id(FAZIT_FOLIE)[2341].text_frame, fragen, 14)
    tl = Timeline().auto()
    for k in range(len(FAZIT)):
        tl.add('fade', 2342, at=k * 500, dur=500, para=k)
    tl.click()
    for k in range(len(fragen)):
        tl.add('fade', 2341, at=k * 300, dur=500, para=k)
    tl.add('fade', danke.shape_id, at=len(fragen) * 300, dur=500)
    set_timing(FAZIT_FOLIE, tl)
    FAZIT_FOLIE.notes_slide.notes_text_frame.text = notizen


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
s = F_BILD
PORTRAETS_TEXT = ''
if portraet('edison') or portraet('tesla'):  # Fotos nur mit Nachweis (Fotograf, Jahr, Fundort)
    nachweis_datei = PORTRAETS / 'nachweis.json'
    assert nachweis_datei.exists(), 'Porträts ohne assets/portraets/nachweis.json: Bildnachweis ergänzen.'
    PORTRAETS_TEXT = ' Porträts: ' + '; '.join(json.loads(nachweis_datei.read_text(encoding='utf-8')).values()) + '.'
fill(s, {2340: ('Bildnachweis: Herkunft aller Bilder', TITEL_PT)}, 'Anhang – nur bei Nachfragen zeigen.')
sh = shapes_by_id(s)
for sid, x, zeilen in (
    (2342, 1.25, ['Folie 1: William Allen Rogers, Stich für «Harper’s Weekly», 1889; De Agostini/Getty Images, aus '
                  '{natgeo}. Abdunkeln und Aufleuchten im Video: eigene Bearbeitung.',
                  'Folie 2:' + PORTRAETS_TEXT + ' Schriftzug der Westinghouse Electric Company, Ende 19. Jahrhundert.',
                  'Folie 3: Grafik zur Weltindustrie, eigene Darstellung nach {bairoch}.']),
    (2341, 5.28, ['Folie 5: Auburn 1890, kolorierte Illustration; Granger/Cordon Press, aus {natgeo}.',
                  'Folie 9: Currier & Ives, «The Electric Light», Lithografie, 1880 {met}; MPI/Getty Images, aus {natgeo}.']),
):
    set_paras(sh[sid].text_frame, zeilen, 11, rich=True)
    place(sh[sid], x, 1.64, 3.47, 3.2, anchor='t')
    space_after(sh[sid].text_frame, 8)
textbox(s, 'Hinweis', 1.25, 1.24, 7.5, 0.3,
        [('Bilder nur für den Unterricht; die Rechte liegen bei Agenturen, Archiven und Westinghouse', SANS, 11, False, True)])

# ---------- Übergänge: Verblassen bei Themenwechseln, Schieben bei Abfolgen (0,4–0,6 s) ----------
# Schieben «l»: der Inhalt wandert nach links = tiefer ins Detail; «r»: nach rechts = zurück zur Übersicht.
set_transition(S[I_INTRO], None)
for folie, art, dauer, richtung in (
        (S[I_FIRMEN], 'fade', 500, None), (S[I_CHART], 'fade', 500, None), (S[I_SPANNUNG], 'fade', 500, None),
        (S[I_V1], 'push', 600, 'l'), (S[I_V2], 'push', 600, 'l'), (S[I_WARUM], 'push', 600, 'r'),
        (F_EUROPA, 'fade', 500, None), (S[I_MYTHEN], 'fade', 500, None), (S[I_HEUTE], 'fade', 500, None),
        (FAZIT_FOLIE, 'push', 600, 'r')):
    set_transition(folie, art, dauer, richtung)
for folie in (*QUELLENFOLIEN, F_BILD):
    set_transition(folie, 'fade', 400)

# ---------- Aufräumen ----------
for slide in S:  # Die Vorlage nennt an einzelnen Stellen die ältere Schrift «Source Sans Pro».
    for el in slide._element.iter(A + 'latin', A + 'ea', A + 'cs', A + 'sym'):
        if el.get('typeface') == 'Source Sans Pro':
            el.set('typeface', SANS)
prs.core_properties.title = 'Der Stromkrieg – Edison vs. Tesla und die Rolle von George Westinghouse'
prs.core_properties.author = 'Simon Bruder'

FOLIEN = [S[I_INTRO], S[I_FIRMEN], S[I_CHART], S[I_SPANNUNG], S[I_V1], S[I_V2], S[I_WARUM], F_EUROPA,
          S[I_MYTHEN], S[I_HEUTE], FAZIT_FOLIE, *QUELLENFOLIEN, F_BILD]
ordne(prs, FOLIEN)
fazit_fragen(FRAGEN_MIT, '\n\n'.join(K(k) for k in ('fazit', 'frage1', 'frage2', 'frage3')))
prs.save(OUT_MIT)
print('OK', OUT_MIT, len(prs.slides), 'Folien')
fazit_fragen(FRAGEN_OHNE, K('fazit'))
prs.save(OUT_OHNE)
print('OK', OUT_OHNE, len(prs.slides), 'Folien')
