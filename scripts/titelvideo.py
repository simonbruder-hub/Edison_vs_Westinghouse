"""Kurzes, stummes Video für die Titelfolie (bildfüllend, 16:9): In New York gehen die Lampen an.

Grundlage ist der Stich von William Allen Rogers für «Harper's Weekly» (1889). Das Video beginnt mit dem
unveränderten Bild; dann fährt die Kamera langsam heran, das Bild wird abgedunkelt, die Lampen zünden nacheinander,
und am Ende leuchtet die Stadt wieder (eigene Bearbeitung).

Eingabe:  latex/handout/bilder/new_york_nacht_1889.jpg
Ausgabe:  assets/titelvideo.mp4 (H.264, 1280 × 720, 25 Bilder/s, ohne Ton), assets/titelvideo_poster.jpg (erstes Bild)
          und assets/titelvideo_ende.jpg (letztes Bild; für den Morph auf Folie 2 und das Fazit)
Aufruf:   python3 scripts/titelvideo.py     (braucht numpy, Pillow und ffmpeg)
"""
import shutil
import subprocess
import tempfile
from pathlib import Path

import numpy as np
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
BILD = ROOT / 'latex' / 'handout' / 'bilder' / 'new_york_nacht_1889.jpg'
VIDEO = ROOT / 'assets' / 'titelvideo.mp4'
POSTER = ROOT / 'assets' / 'titelvideo_poster.jpg'
ENDE = ROOT / 'assets' / 'titelvideo_ende.jpg'
W, H, FPS = 1280, 720, 25
ZOOM, ZOOM_MITTE = 1.06, (0.56, 0.45)  # langsame Kamerafahrt bis 106 %, Ziel leicht rechts der Mitte
LAMPEN_OBEN = 31  # oberer Rand des Zuschnitts, in dem die Lampen gemessen wurden (Bildhöhe 664)

# Ablauf in Sekunden
T_HALTEN, T_DUNKEL, T_NACHT, T_HELL, T_ENDE = 1.0, 2.4, 3.2, 8.6, 11.0
DUNKEL = 0.12                      # Resthelligkeit der Nacht ohne Lampen
NACHTFARBE = np.array([0.60, 0.75, 1.0], dtype=np.float32)

# Lampen im zugeschnittenen Bild: (x, y, Radius in Pixeln, Zündzeitpunkt in Sekunden)
LAMPEN = [
    (132, 160, 200, 3.3),                                          # grosse Bogenlampe links
    (130, 290, 120, 4.2), (250, 308, 60, 4.5), (350, 268, 70, 4.8), (395, 322, 60, 5.0),   # Läden, Bahnhof, Tram
    (677, 317, 115, 5.5), (745, 316, 115, 5.8), (822, 312, 120, 6.1), (891, 312, 120, 6.4),
    (979, 309, 125, 6.7), (1078, 305, 130, 7.0), (1178, 302, 135, 7.3), (1234, 299, 135, 7.6),  # Arkade, von hinten nach vorn
]


def zuschnitt():
    """Bild auf 1280 Pixel Breite, dann auf 16:9 zugeschnitten; gibt auch den oberen Rand des Zuschnitts zurück."""
    src = Image.open(BILD).convert('RGB')
    im = src.resize((W, round(src.height * W / src.width)), Image.LANCZOS)
    oben = round((im.height - H) * 0.33)
    return im.crop((0, oben, W, oben + H)), oben


def kamera(bild, t):
    """Langsame Fahrt heran: Ausschnitt um ZOOM_MITTE, weich von 100 % auf ZOOM."""
    s = 1 + (ZOOM - 1) * float(weich(t / T_ENDE))
    bw, bh = W / s, H / s
    x0 = min(max(W * ZOOM_MITTE[0] - bw / 2, 0), W - bw)
    y0 = min(max(H * ZOOM_MITTE[1] - bh / 2, 0), H - bh)
    return bild.resize((W, H), Image.BICUBIC, box=(x0, y0, x0 + bw, y0 + bh))


def weich(x):
    x = np.clip(x, 0.0, 1.0)
    return x * x * (3 - 2 * x)


def zuenden(tau):
    """Helligkeit einer Lampe tau Sekunden nach dem Zünden: kurzes Flackern, dann ruhig."""
    if tau < 0:
        return 0.0
    for bis, wert in ((0.06, 0.9), (0.12, 0.15), (0.20, 1.0), (0.26, 0.5)):
        if tau < bis:
            return wert
    return 1.0 - 0.3 * float(np.exp(-(tau - 0.26) / 0.15))


def main():
    bild, oben = zuschnitt()
    POSTER.parent.mkdir(exist_ok=True)
    bild.save(POSTER, quality=93)
    versatz = LAMPEN_OBEN - oben
    a = np.asarray(bild).astype(np.float32) / 255
    yy, xx = np.mgrid[0:H, 0:W].astype(np.float32)
    scheine = []
    for x, y, r, _ in LAMPEN:
        dy = yy - (y + versatz)
        ry = np.where(dy > 0, r * 2.2, r)          # nach unten weiter: Spiegelung auf der nassen Strasse
        scheine.append(np.exp(-(((xx - x) / r) ** 2 + (dy / ry) ** 2) / 2).astype(np.float32))

    tmp = Path(tempfile.mkdtemp(prefix='titelvideo_'))
    n = round(T_ENDE * FPS)
    for k in range(n + 1):
        t = k / FPS
        if t <= T_HALTEN or t >= T_HELL + 1.4:
            frame = a
        else:
            if t < T_NACHT:
                grund = 1 - (1 - DUNKEL) * weich((t - T_HALTEN) / (T_DUNKEL - T_HALTEN))
            else:
                grund = DUNKEL + (1 - DUNKEL) * weich((t - T_HELL) / 1.4)
            hell = np.full((H, W), grund, dtype=np.float32)
            for schein, (_, _, _, t0) in zip(scheine, LAMPEN):
                hell += zuenden(t - t0) * schein
            hell = np.clip(hell, 0, 1)[..., None]
            frame = a * hell * (1 - (1 - hell) * (1 - NACHTFARBE))
        bild_k = kamera(Image.fromarray((np.clip(frame, 0, 1) * 255 + 0.5).astype(np.uint8)), t)
        bild_k.save(tmp / f'f_{k:04d}.png', compress_level=1)
        if k == n:
            bild_k.save(ENDE, quality=93)

    subprocess.run(['ffmpeg', '-y', '-loglevel', 'error', '-framerate', str(FPS), '-i', str(tmp / 'f_%04d.png'),
                    '-c:v', 'libx264', '-profile:v', 'high', '-pix_fmt', 'yuv420p', '-crf', '19', '-preset', 'slow',
                    '-movflags', '+faststart', '-an', str(VIDEO)], check=True)
    shutil.rmtree(tmp)
    print('OK', VIDEO, f'{VIDEO.stat().st_size / 1e6:.1f} MB,', n + 1, 'Bilder;', POSTER, ENDE)


if __name__ == '__main__':
    main()
