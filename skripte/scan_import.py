"""
Scan-Import für Kart-Rundenzeiten (Ausdrucke der Zeitnahme "TranX3")
====================================================================
Liest den Scan eines Rennergebnisses (PDF oder Bild) und schreibt eine
Excel-Datei, die 55Runden.py direkt auswerten kann.

BENUTZUNG
  Scan in den Ordner "Input" legen, unten SCAN_DATEIEN eintragen, Skript starten.
  Besteht ein Rennen aus mehreren Dateien (ein Bild je Seite), alle in der
  richtigen Reihenfolge angeben, mit Komma getrennt.
  Je Start wird EIN Rennen eingelesen. Geht auch im Terminal:
      python scan_import.py "Seite 1.jpg" "Seite 2.jpg" "Seite 3.jpg"

EINMALIG INSTALLIEREN
      pip install opencv-python pypdfium2 openpyxl pillow numpy
  Optional, nur für das Lesen der Fahrernamen auf dem Mac:
      pip install ocrmac

ERGEBNIS
  Ordner "Rundenzeiten", darin je Rennen eine Excel-Datei mit zwei Blättern:
    <Datum, Lauf>   Zeile 1 = Namen, Zeile 2 = Kartnummern, danach Runde 0, 1, 2 ...
                    Gelbe Zellen sind mit dem Blatt "Prüfung" verknüpft.
    "Prüfung"       Abgleich je Fahrer mit der Ergebnistabelle auf Seite 1
                    und Bildausschnitte aller unsicheren Zellen. Korrekturen dort
                    in Spalte E eintragen, sie gelten sofort auch im ersten Blatt.

SO FUNKTIONIERT ES
  1. Seite gerade drehen, gewölbtes oder welliges Papier glattziehen, auf einheitliche
     Größe bringen.
  2. Tabellenlinien entfernen, einzelne Ziffern freistellen.
  3. Jede Ziffer mit einem kleinen neuronalen Netz erkennen. Es wurde mit den
     Ziffern aus sechs Rennen (2023-2025), scharf und als unscharfe Fotos,
     trainiert und steckt am Ende dieser Datei. Es wird nichts ins Internet geschickt.
  4. Unsichere Ziffern ein zweites Mal mit anderen Helligkeitsschwellen lesen.
  5. Kontrolle: Rundenzahl, Bestzeit, letzte Rundenzeit und Abstand stehen auch
     in der Ergebnistabelle. Passen sie nicht zusammen, wird es gemeldet.
"""

import base64
import io
import re
import sys
import unicodedata
import warnings
import zipfile
import zlib
from pathlib import Path

import cv2
import numpy as np
from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelBild
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image

# Auf Macs mit M4-Chip meldet NumPy bei Matrixrechnungen Warnungen wie "divide by zero
# encountered in matmul", obwohl die Ergebnisse stimmen (bekannter Fehler in Apples
# Rechenbibliothek Accelerate). Nur diese eine Meldung wird ausgeblendet.
warnings.filterwarnings('ignore', message='.*encountered in matmul', category=RuntimeWarning)

# =============================================================================
# KONFIGURATION
# =============================================================================

# Projektordner: der Ordner über "skripte". Wird automatisch gefunden.
BASIS_PFAD = Path(__file__).resolve().parent.parent

# Unterordner (in BASIS_PFAD), in dem die Scans liegen
INPUT_ORDNER = 'Input'

# Alle Dateien EINES Rennens, Seite 1 zuerst. Kommas nicht vergessen!
# Ein PDF mit mehreren Seiten ist nur eine Datei: ['Rennen.pdf']
SCAN_DATEIEN = [
    '2024-09-29 Erzgebirgsring 55R.pdf',
]

# Unterordner (in BASIS_PFAD) für die erzeugten Excel-Dateien
AUSGABE_ORDNER = 'Rundenzeiten'

# Ziffern, bei denen sich die Erkennung weniger sicher ist, werden gelb markiert.
# Höher = es wird mehr markiert.
MIN_SICHERHEIT = 0.95

# =============================================================================
# ENDE KONFIGURATION
# =============================================================================

TABELLENBREITE = 2200   # Pixelbreite, auf die jede Tabelle skaliert wird
SCAN_DPI = 300          # Auflösung, mit der PDF-Seiten gerendert werden


# -----------------------------------------------------------------------------
# 1. Seiten laden und ausrichten
# -----------------------------------------------------------------------------

def lade_seiten(pfad: Path):
    """Gibt je Seite (Graubild, PDF-Seite oder None) zurück."""
    if pfad.suffix.lower() == '.pdf':
        try:
            import pypdfium2 as pdfium
        except ImportError:
            raise SystemExit('Zum Lesen von PDFs fehlt ein Paket: pip install pypdfium2')
        pdf = pdfium.PdfDocument(str(pfad))
        seiten = []
        for i in range(len(pdf)):
            seite = pdf[i]
            bild = seite.render(scale=SCAN_DPI / 72, grayscale=True).to_numpy()
            seiten.append((np.ascontiguousarray(bild.reshape(bild.shape[:2])), seite))
        return seiten
    # np.fromfile statt cv2.imread: kommt auch mit Umlauten im Pfad zurecht
    bild = cv2.imdecode(np.fromfile(str(pfad), np.uint8), cv2.IMREAD_GRAYSCALE)
    if bild is None:
        raise ValueError(f'Datei ist weder PDF noch lesbares Bild: {pfad.name}')
    return [(bild, None)]


def schwarzweiss(grau, schwelle=None):
    """Schrift = 255, Papier = 0. Lokal berechnet, damit Schatten nicht stören."""
    if schwelle is None:
        # Blasse Fotos brauchen eine kleinere Schwelle, sonst zerfallen dünne Ziffern
        kontrast = np.median(grau) - np.percentile(grau, 1)
        schwelle = float(np.clip(22 * kontrast / 180, 8, 22))
    return cv2.adaptiveThreshold(cv2.GaussianBlur(grau, (3, 3), 0), 255,
                                 cv2.ADAPTIVE_THRESH_MEAN_C,
                                 cv2.THRESH_BINARY_INV, 45, schwelle)


def grober_winkel(grau):
    """
    Schätzt die Schieflage in Grad: Bei richtigem Winkel liegen Schrift und Linien
    genau in Zeilen, und der Wechsel zwischen dunkel und hell ist am stärksten.
    """
    faktor = 800 / grau.shape[1]
    klein = cv2.resize(schwarzweiss(grau), None, fx=faktor, fy=faktor,
                       interpolation=cv2.INTER_AREA)
    h, w = klein.shape

    def schaerfe(winkel):
        m = cv2.getRotationMatrix2D((w / 2, h / 2), winkel, 1)
        zeilensummen = cv2.warpAffine(klein, m, (w, h)).sum(axis=1, dtype=float)
        return np.square(np.diff(zeilensummen)).sum()

    grob = max(np.arange(-5, 5.01, 0.25), key=schaerfe)
    return float(max(np.arange(grob - 0.25, grob + 0.26, 0.05), key=schaerfe))


def schlangenlinien(grau):
    """
    Findet Tabellenlinien auch auf welligem Papier: Jede zusammenhängende dünne
    Linie zählt, egal wie sie sich schlängelt. Gibt je Linie Anfangs- und Endpunkt.
    """
    h, w = grau.shape
    striche = cv2.morphologyEx(schwarzweiss(grau), cv2.MORPH_OPEN, np.ones((1, 25), np.uint8))
    # Kleine Lücken schließen: An den Treppenstufen einer schrägen Linie reißt sie ab
    striche = cv2.dilate(striche, np.ones((3, 21), np.uint8))
    anzahl, nummern, werte, _ = cv2.connectedComponentsWithStats(striche, connectivity=8)
    linien = []
    for i in range(1, anzahl):
        x, y, b, hoehe, _ = werte[i]
        if b < 0.5 * w or hoehe > 0.06 * h:
            continue
        feld = nummern[y:y + hoehe, x:x + b] == i
        # Höhe der Linie kurz hinter dem Anfang und kurz vor dem Ende
        yl, yr = [y + np.where(feld[:, sp])[0].mean() for sp in (slice(12, 30), slice(-30, -12))]
        linien.append((x + 10, yl, x + b - 10, yr))
    return np.array(linien, dtype=float) if linien else None


def ausrichten(grau, wellig=False):
    """
    Dreht die Seite gerade, entzerrt schräge Fotos und skaliert die Tabelle auf
    TABELLENBREITE. Gibt (Bild, x-Position des linken Tabellenrands, 3x3-Matrix
    der Umrechnung) zurück. wellig=True ist für geknicktes oder gewelltes Papier.
    """
    # Kleine Fotos zuerst vergrößern, damit Linien sicher gefunden werden
    vorab = np.eye(3)
    if grau.shape[1] < 2000:
        f = 2400 / grau.shape[1]
        vorab = np.diag([f, f, 1.0])
    h, w = [int(round(n * vorab[0, 0])) for n in grau.shape]
    # Schritt 1: grob gerade drehen (nur nötig, wenn das Blatt schief eingelegt war)
    gerade = cv2.warpPerspective(grau, vorab, (w, h), flags=cv2.INTER_CUBIC, borderValue=255)
    winkel = grober_winkel(gerade)
    if abs(winkel) > 1:
        drehung = np.vstack([cv2.getRotationMatrix2D((w / 2, h / 2), winkel, 1), [0, 0, 1]])
        vorab = drehung @ vorab
        gerade = cv2.warpPerspective(grau, vorab, (w, h), flags=cv2.INTER_CUBIC, borderValue=255)
    # Schritt 2: Feinkorrektur und Tabellenbreite aus den Tabellenlinien
    # (nur waagerechte Striche behalten, das macht die Suche viel schneller)
    if wellig:
        linien = schlangenlinien(gerade)
    else:
        striche = cv2.morphologyEx(schwarzweiss(gerade), cv2.MORPH_OPEN, np.ones((1, 40), np.uint8))
        linien = cv2.HoughLinesP(striche, 1, np.pi / 1800, 300,
                                 minLineLength=int(w * 0.5), maxLineGap=15)
    if linien is None:
        return None
    linien = linien.reshape(-1, 4).astype(float)
    winkel = np.degrees(np.arctan2(linien[:, 3] - linien[:, 1],
                                   linien[:, 2] - linien[:, 0]))
    waagerecht = np.abs(winkel) < 5
    if not waagerecht.any():
        return None
    linien, winkel = linien[waagerecht], winkel[waagerecht]

    ecken = fluchtende_ecken(linien, winkel, h)
    if ecken is not None:
        # Foto mit Perspektive: Tabelle auf ein echtes Rechteck ziehen
        (x0, y0), (x1, _), (_, y2), _ = ecken
        skala = TABELLENBREITE / np.mean([ecken[1][0] - x0, ecken[3][0] - ecken[2][0]])
        links, oben, unten = 150.0, y0 * skala, y2 * skala
        ziel = np.float32([[links, oben], [links + TABELLENBREITE, oben],
                           [links, unten], [links + TABELLENBREITE, unten]])
        matrix = cv2.getPerspectiveTransform(np.float32(ecken), ziel) @ vorab
        breite = TABELLENBREITE + 300
    else:
        links = np.percentile(linien[:, 0], 10)
        skala = TABELLENBREITE / (np.percentile(linien[:, 2], 90) - links)
        links *= skala
        drehung = cv2.getRotationMatrix2D((w / 2, h / 2), float(np.median(winkel)), 1) * skala
        matrix = np.vstack([drehung, [0, 0, 1]]) @ vorab
        breite = int(w * skala)
    groesse = (breite, int(h * skala) + 40)
    bild = cv2.warpPerspective(grau, matrix, groesse, flags=cv2.INTER_CUBIC, borderValue=255)
    # Schritt 3: gewölbtes Papier glattziehen
    glatt = (glaetten_wellig if wellig else glaetten)(grau, bild, links, matrix)
    return (bild if glatt is None else glatt), links, matrix


def glaetten(grau, bild, links, matrix):
    """
    Zieht gewölbtes Papier glatt. Auf einem gewölbten Blatt sind die Tabellenlinien
    gebogen. An vielen kurzen Linienstücken wird die Neigung gemessen und daraus
    eine glatte Verschiebung g(x, y) berechnet, nach der alle Linien waagerecht sind.
    Gibt das geglättete Bild zurück oder None, wenn das Blatt schon flach ist.
    """
    striche = cv2.morphologyEx(schwarzweiss(bild), cv2.MORPH_OPEN, np.ones((1, 40), np.uint8))
    # Neigung aller Linienstücke in senkrechten Streifen von 110 Pixeln Breite messen
    stuecke, streifen = [], 110
    for x0 in range(int(links), int(links) + TABELLENBREITE - streifen + 1, streifen):
        anzahl, nummern, werte, _ = cv2.connectedComponentsWithStats(
            striche[:, x0:x0 + streifen], connectivity=8)
        for i in range(1, anzahl):
            _, y, b, h, flaeche = werte[i]
            if b < 0.9 * streifen or h > 25 or flaeche > 12 * b:
                continue
            ys, xs = np.where(nummern[y:y + h] == i)
            neigung = np.polyfit(xs, ys, 1)[0]
            stuecke.append((x0 + streifen / 2, y + ys.mean(), neigung))
    if len(stuecke) < 100:
        return None
    x, y, s = np.array(stuecke).T
    hoehe = bild.shape[0]

    # g(x, y) = Summe aus c * u^i * v^j mit u, v = Position zwischen 0 und 1.
    # Entlang einer Linie muss y + g gleich bleiben. Das ergibt je Linienstück eine
    # lineare Gleichung: g_x + Neigung * g_y = -Neigung
    potenzen = [(i, j) for i in range(1, 5) for j in range(0, 5)]

    def u_v(x, y):
        return (x - links) / TABELLENBREITE, y / hoehe

    u, v = u_v(x, y)
    a = np.column_stack([i * u ** (i - 1) * v ** j / TABELLENBREITE
                         + (s * u ** i * j * v ** (j - 1) / hoehe if j else 0)
                         for i, j in potenzen])
    gut = np.abs(s - np.median(s)) < 0.12
    for _ in range(6):          # Ausreißer (Schatten, Wörter) schrittweise verwerfen
        if gut.sum() < 100:
            return None
        # leichte Dämpfung hält die Fläche dort ruhig, wo keine Linien sind
        d = np.eye(len(potenzen)) * 1e-4 * np.sqrt(gut.sum()) / TABELLENBREITE
        c = np.linalg.lstsq(np.vstack([a[gut], d]),
                            np.concatenate([-s[gut], np.zeros(len(d))]), rcond=None)[0]
        rest = np.abs(a @ c + s)
        gut = rest < max(0.006, 3 * np.median(rest[gut]))

    def g(x, y):
        # Außerhalb des Bereichs mit Linien die Verschiebung vom Rand übernehmen
        u, v = u_v(np.clip(x, links, links + TABELLENBREITE), np.clip(y, y_min, y_max))
        return sum(k * u ** i * v ** j for k, (i, j) in zip(c, potenzen))

    y_min, y_max = y[gut].min(), y[gut].max()
    if np.abs(g(x[gut], y[gut])).max() < 8:
        return None             # flach genug: Scans bleiben unverändert

    # Rückwärts rechnen: Wo im Foto liegt der Punkt (x, y) des glatten Bildes?
    # Grobes Raster genügt, dazwischen wird weich übergeblendet.
    raster = 8
    gx, gy = np.meshgrid(np.arange(0, bild.shape[1] + raster, raster, dtype=float),
                         np.arange(0, hoehe + raster, raster, dtype=float))
    alt = gy.copy()
    for _ in range(12):
        alt = gy - g(gx, alt)
    punkte = np.stack([gx, alt], axis=-1).reshape(-1, 1, 2)
    quelle = cv2.perspectiveTransform(punkte, np.linalg.inv(matrix)).reshape(*gx.shape, 2)
    # Raster auf volle Bildgröße bringen
    zx, zy = np.meshgrid(np.arange(bild.shape[1], dtype=np.float32) / raster,
                         np.arange(hoehe, dtype=np.float32) / raster)
    karten = [cv2.remap(quelle[..., k].astype(np.float32), zx, zy, cv2.INTER_LINEAR)
              for k in (0, 1)]
    return cv2.remap(grau, *karten, cv2.INTER_CUBIC, borderValue=255)


def glaetten_wellig(grau, bild, links, matrix):
    """
    Wie glaetten(), aber für Knicke und enge Wellen: Statt einer einzigen glatten
    Fläche darf sich die Verschiebung alle 100 Pixel ändern. In drei Durchgängen
    wird das Ergebnis jeweils nachgemessen und verfeinert.
    """
    hoehe, breite = bild.shape
    knoten_x = np.linspace(0, 1, 23)        # Stützstellen über die Tabellenbreite
    knoten_y = np.linspace(0, 1, 8)         # Stützstellen über die Seitenhöhe
    nx, ny = len(knoten_x), len(knoten_y)
    fein = np.linspace(0, 1, 2201)
    huete = np.array([np.interp(fein, knoten_x, e) for e in np.eye(nx)])
    summe = np.cumsum(huete, axis=1) * (fein[1] - fein[0])      # Fläche unter jedem "Hut"

    # Karte: Welche Stelle im Foto gehört zu welchem Punkt des geglätteten Bildes?
    raster = 8
    gx, gy = np.meshgrid(np.arange(0, breite + raster, raster, dtype=float),
                         np.arange(0, hoehe + raster, raster, dtype=float))
    quelle = cv2.perspectiveTransform(np.stack([gx, gy], axis=-1).reshape(-1, 1, 2),
                                      np.linalg.inv(matrix)).reshape(*gx.shape, 2)
    zx, zy = np.meshgrid(np.arange(breite, dtype=np.float32) / raster,
                         np.arange(hoehe, dtype=np.float32) / raster)

    # Dämpfung: Nachbarwerte sollen sich ähneln, nach unten stärker als zur Seite
    glatt_x = np.kron(np.diff(np.eye(nx), axis=0), np.eye(ny)) * 0.4
    glatt_y = np.kron(np.eye(nx), np.diff(np.eye(ny), axis=0)) * 1.5
    daempfung = np.vstack([glatt_x, glatt_y, np.eye(nx * ny) * 0.05])

    streifen = 60
    for _ in range(3):
        striche = cv2.morphologyEx(schwarzweiss(bild), cv2.MORPH_OPEN, np.ones((1, 25), np.uint8))
        striche = cv2.dilate(striche, np.ones((1, 9), np.uint8))
        stuecke = []
        for x0 in range(int(links), int(links) + TABELLENBREITE - streifen + 1, streifen // 2):
            anzahl, nummern, werte, _ = cv2.connectedComponentsWithStats(
                striche[:, x0:x0 + streifen], connectivity=8)
            for i in range(1, anzahl):
                _, y, b, h, flaeche = werte[i]
                if b < 0.95 * streifen or h > 18 or flaeche > 9 * b:
                    continue
                ys, xs = np.where(nummern[y:y + h] == i)
                stuecke.append((x0 + streifen / 2, y + ys.mean(), np.polyfit(xs, ys, 1)[0]))
        if len(stuecke) < 100:
            break
        x, y, s = np.array(stuecke).T
        u, v = (x - links) / TABELLENBREITE, y / hoehe
        in_x = np.array([np.interp(u, knoten_x, e) for e in np.eye(nx)])
        in_y = np.array([np.interp(v, knoten_y, e) for e in np.eye(ny)])
        a = np.einsum('in,jn->nij', in_x, in_y).reshape(len(s), -1)
        gut = np.abs(s - np.median(s)) < 0.2
        for _ in range(6):      # Ausreißer schrittweise verwerfen
            c = np.linalg.lstsq(np.vstack([a[gut], daempfung]),
                                np.concatenate([-s[gut], np.zeros(len(daempfung))]), rcond=None)[0]
            rest = np.abs(a @ c + s)
            gut = rest < max(0.012, 3 * np.median(rest[gut]))
        c = c.reshape(nx, ny) * TABELLENBREITE

        def g(px, py):
            u = np.clip((px - links) / TABELLENBREITE, 0, 1)
            v = np.clip(py, y[gut].min(), y[gut].max()) / hoehe
            in_x = np.array([np.interp(u, fein, z) for z in summe])
            in_y = np.array([np.interp(v, knoten_y, e) for e in np.eye(ny)])
            return np.einsum('i...,j...,ij->...', in_x, in_y, c)

        alt = gy.copy()
        for _ in range(8):
            alt = gy - g(gx, alt)
        # Neue Verschiebung hinter die bisherige Karte schalten
        karte = [(gx / raster).astype(np.float32), (alt / raster).astype(np.float32)]
        quelle = np.stack([cv2.remap(quelle[..., k].astype(np.float32), *karte, cv2.INTER_LINEAR,
                                     borderMode=cv2.BORDER_REPLICATE) for k in (0, 1)], axis=-1)
        voll = [cv2.remap(quelle[..., k].astype(np.float32), zx, zy, cv2.INTER_LINEAR,
                          borderMode=cv2.BORDER_REPLICATE) for k in (0, 1)]
        bild = cv2.remap(grau, *voll, cv2.INTER_CUBIC, borderValue=255)
    return bild


def fluchtende_ecken(linien, winkel, hoehe):
    """
    Prüft, ob die Tabelle perspektivisch verzerrt ist (Handyfoto). Dann ändern
    sich Neigung, linker und rechter Rand der Linien von oben nach unten.
    Gibt die vier Ecken (lo, ro, lu, ru) zurück oder None, wenn alles gerade ist.
    """
    mitte = (linien[:, 1] + linien[:, 3]) / 2
    oben, unten = np.percentile(mitte, 2), np.percentile(mitte, 98)
    if unten - oben < 0.3 * hoehe:
        return None

    def gerade(y, wert, toleranz):
        """Ausgleichsgerade wert(y), Ausreißer werden schrittweise verworfen."""
        ok = np.abs(wert - np.median(wert)) < toleranz * 8
        for _ in range(6):
            if ok.sum() < 8:
                return None
            p = np.polyfit(y[ok], wert[ok], 1)
            ok = np.abs(wert - np.polyval(p, y)) < toleranz
        return p if ok.sum() >= 8 else None

    breite = np.median(linien[:, 2] - linien[:, 0])
    # Nur Linien, die (fast) über die ganze Tabelle gehen, zeigen die Ränder
    lang = linien[:, 2] - linien[:, 0] > 0.97 * np.percentile(linien[:, 2] - linien[:, 0], 90)
    neigung = gerade(mitte, winkel, 0.35)
    rand_l = gerade(linien[lang, 1], linien[lang, 0], 12)
    rand_r = gerade(linien[lang, 3], linien[lang, 2], 12)
    if neigung is None or rand_l is None or rand_r is None:
        return None
    # Lohnt sich die Entzerrung? Abweichung in Pixeln zwischen oben und unten
    kippt = abs(np.tan(np.radians(neigung[0] * (unten - oben)))) * breite
    schert = max(abs(rand_l[0]), abs(rand_r[0])) * (unten - oben)
    if max(kippt, schert) < 12:
        return None

    ecken = []
    for y in (oben, unten):
        xl = np.polyval(rand_l, y)
        steigung = np.tan(np.radians(np.polyval(neigung, y)))
        # Punkt auf dem rechten Rand, der auf derselben Tabellenlinie liegt
        yr = y
        for _ in range(5):
            xr = np.polyval(rand_r, yr)
            yr = y + steigung * (xr - xl)
        ecken += [(xl, y), (xr, yr)]
    return ecken


# -----------------------------------------------------------------------------
# 2. Ziffern freistellen und zu Zeilen gruppieren
# -----------------------------------------------------------------------------

class Zeichen:
    """Ein freigestelltes Zeichen: Position (x, y, b, h) und Schwarzweißbild."""
    __slots__ = ('x', 'y', 'b', 'h', 'bild')

    def __init__(self, x, y, b, h, bild):
        self.x, self.y, self.b, self.h, self.bild = int(x), int(y), int(b), int(h), bild

    @property
    def rechts(self):
        return self.x + self.b

    @property
    def mitte_y(self):
        return self.y + self.h / 2


def finde_zeichen(bild, schwelle=None):
    """Sucht alles, was die Größe einer Ziffer hat."""
    sw = schwarzweiss(bild, schwelle)
    # Lange waagerechte Linien finden und wegnehmen
    linien = cv2.morphologyEx(sw, cv2.MORPH_OPEN, np.ones((1, 60), np.uint8))
    # Ebenso den senkrechten Tabellenrand: länger als eine Ziffer hoch ist
    rand = cv2.morphologyEx(sw, cv2.MORPH_OPEN, np.ones((55, 1), np.uint8))
    sw = cv2.subtract(sw, cv2.dilate(linien, np.ones((3, 9), np.uint8)))
    sw = cv2.subtract(sw, cv2.dilate(rand, np.ones((9, 3), np.uint8)))

    anzahl, nummern, werte, _ = cv2.connectedComponentsWithStats(sw, connectivity=8)
    ergebnis = []
    for i in range(1, anzahl):
        x, y, b, h, flaeche = werte[i]
        if not (20 <= h <= 34 and 4 <= b <= 80 and flaeche > 50):
            continue
        ausschnitt = (nummern[y:y + h, x:x + b] == i).astype(np.uint8) * 255
        # Berühren sich zwei Ziffern, ist das Stück zu breit -> gleichmäßig teilen
        teile = 1 if b <= 25 else max(2, round(b / 19.5))
        for t in range(teile):
            xa, xb = int(t * b / teile), int((t + 1) * b / teile)
            stueck = ausschnitt[:, xa:xb]
            ys, xs = np.where(stueck > 0)
            if len(ys) < 40 or ys.max() + 1 - ys.min() < 18:
                continue
            y0, y1, x0, x1 = ys.min(), ys.max() + 1, xs.min(), xs.max() + 1
            ergebnis.append(Zeichen(x + xa + x0, y + y0, x1 - x0, y1 - y0,
                                    stueck[y0:y1, x0:x1]))
    return ergebnis


def gruppiere_zeilen(zeichen):
    """Fasst Zeichen auf gleicher Höhe zu Textzeilen zusammen."""
    zeilen = []
    for z in sorted(zeichen, key=lambda z: z.mitte_y):
        if zeilen and z.mitte_y - np.median([a.mitte_y for a in zeilen[-1][-12:]]) < 16:
            zeilen[-1].append(z)
        else:
            zeilen.append([z])
    for zeile in zeilen:
        zeile.sort(key=lambda z: z.x)
    return zeilen


def gruppiere_zellen(zeile, luecke=32):
    """Trennt eine Zeile an großen Lücken in einzelne Tabellenzellen."""
    zellen = [[zeile[0]]]
    for z in zeile[1:]:
        if z.x - zellen[-1][-1].rechts < luecke:
            zellen[-1].append(z)
        else:
            zellen.append([z])
    return zellen


# -----------------------------------------------------------------------------
# 3. Ziffern erkennen
# -----------------------------------------------------------------------------

def _als_vektor(z: Zeichen):
    """Bringt ein Zeichen auf 20 x 16 Pixel, das Eingabeformat des Netzes."""
    b = max(2, min(16, round(z.b * 20 / z.h)))
    klein = cv2.resize(z.bild, (b, 20), interpolation=cv2.INTER_AREA)
    feld = np.zeros((20, 16), np.float32)
    a = (16 - b) // 2
    feld[:, a:a + b] = klein / 255.0
    return feld.ravel()


_netz = None


def lies_ziffern(zeichen):
    """Gibt (Ziffernfolge, Sicherheit der unsichersten Ziffer) zurück."""
    global _netz
    if _netz is None:
        _netz = lade_netz()
    w1, b1, w2, b2 = _netz
    x = np.array([_als_vektor(z) for z in zeichen])
    aus = np.maximum(x @ w1 + b1, 0) @ w2 + b2
    if not np.isfinite(aus).all():      # zur Sicherheit: echte Rechenfehler nicht verschweigen
        raise FloatingPointError('Ziffernerkennung lieferte ungültige Werte')
    p = np.exp(aus - aus.max(axis=1, keepdims=True))
    p /= p.sum(axis=1, keepdims=True)
    return ''.join(str(i) for i in p.argmax(axis=1)), float(p.max(axis=1).min())


def ziffern_zu_ms(s):
    """'100526' -> 60526 ms. Die letzten 3 Ziffern sind immer Tausendstel."""
    if not 4 <= len(s) <= 9:
        return None
    ms, sek = int(s[-3:]), int(s[-5:-3])
    minuten = int(s[-7:-5] or 0)
    stunden = int(s[-9:-7] or 0)
    if sek > 59 or minuten > 59:
        return None
    return ((stunden * 60 + minuten) * 60 + sek) * 1000 + ms


def hat_dezimalpunkt(zeichen):
    """
    Bei einer Zeit wie 58.942 ist die Lücke vor den letzten drei Ziffern größer,
    weil dort der Punkt steht. So werden Überschriften und Namen aussortiert.
    """
    if len(zeichen) < 4:
        return False
    mitten = [z.x + z.b / 2 for z in zeichen]
    luecken = np.diff(mitten)
    return luecken[-3] - (luecken[-1] + luecken[-2]) / 2 > 4


class Zelle:
    """Eine gelesene Rundenzeit samt Bildausschnitt für die Prüfung."""

    def __init__(self, zeichen, bild):
        self.rechts = zeichen[-1].rechts
        text, self.sicherheit = lies_ziffern(zeichen)
        self.ms = ziffern_zu_ms(text)
        # Doppelt so große Lücke wie üblich: Dazwischen ist eine Ziffer verloren gegangen
        luecke = max(np.diff([z.x + z.b / 2 for z in zeichen]), default=0)
        # Unter 10 s fährt niemand eine Runde: Auch dann fehlen Ziffern
        if self.ms is None or not hat_dezimalpunkt(zeichen) or luecke > 36 or self.ms < 10000:
            self.sicherheit = 0.0
        y = zeichen[0].y
        self.bild = bild[max(0, y - 8):y + 36, max(0, zeichen[0].x - 14):self.rechts + 14]


def zweite_lesung(bild, rechts, y):
    """
    Liest eine unsichere oder fehlende Zelle noch einmal mit mehreren
    Helligkeitsschwellen. rechts = rechte Kante der Zeit, y = Zeilenmitte.
    Gibt die sicherste Lesung zurück oder None, wenn nichts Brauchbares dabei ist.
    """
    oben, links = max(0, int(y) - 70), max(0, int(rechts) - 215)
    feld = bild[oben:int(y) + 70, links:int(rechts) + 40]
    lesungen = []
    for schwelle in (5, 7, 9, 11, 13, 16, 19, 22, 26):
        zeichen = [z for z in finde_zeichen(feld, schwelle)
                   if abs(z.mitte_y + oben - y) < 13]
        if not zeichen:
            continue
        zeichen.sort(key=lambda z: z.x)
        # Nachbarspalten abtrennen: nur die Gruppe, die an der rechten Kante endet
        gruppe = min(gruppiere_zellen(zeichen), key=lambda g: abs(g[-1].rechts + links - rechts))
        if abs(gruppe[-1].rechts + links - rechts) > 14 or len(gruppe) < 5:
            continue
        zelle = Zelle(gruppe, feld)
        if zelle.sicherheit > 0:
            zelle.rechts += links
            lesungen.append(zelle)
    if not lesungen:
        return None
    return max(lesungen, key=lambda z: z.sicherheit)


def verbessere(bild, abschnitt):
    """Zweite Lesung für alle unsicheren und fehlenden Zellen eines Abschnitts."""
    spalten = spalten_mitten({i: z[2] for i, z in enumerate(abschnitt)})
    for i, (y, _, zellen) in enumerate(abschnitt):
        for k, z in enumerate(zellen):
            if z.sicherheit < MIN_SICHERHEIT:
                neu = zweite_lesung(bild, z.rechts, y)
                if neu is None or neu.sicherheit <= z.sicherheit:
                    continue
                # Bleibt immer gelb: Eine unscharfe 0 kann auch mehrfach als 4 gelesen
                # werden. Freigeben darf nur die Summenprobe in nutze_abstand().
                if neu.ms != z.ms:
                    neu.sicherheit = min(neu.sicherheit, 0.5)
                    zellen[k] = neu
        # Lücke in einer Spalte, obwohl die Runde danach eine Zeit hat -> Zelle übersehen
        if i + 1 < len(abschnitt):
            for m in spalten:
                if (all(abs(z.rechts - m) > 60 for z in zellen)
                        and any(abs(z.rechts - m) < 60 for z in abschnitt[i + 1][2])):
                    neu = zweite_lesung(bild, m, y)
                    if neu is not None:
                        neu.sicherheit = min(neu.sicherheit, 0.5)
                        zellen.append(neu)


# -----------------------------------------------------------------------------
# 4. Tabellen einer Seite lesen
# -----------------------------------------------------------------------------

def lies_seite(grau, pdf_seite):
    """
    Gibt (Rundenabschnitte, Ergebniszeilen, Kopfdaten) einer Seite zurück. Klappt
    das normale Verfahren nicht gut, wird die Seite als welliges Papier gelesen.
    Diese zweite Lesung gilt nur, wenn sie deutlich besser ist.
    """
    normal = lies_seite_mit(grau, pdf_seite, wellig=False)
    if guete(normal)[1] < 0.03:
        return normal
    gewellt = lies_seite_mit(grau, pdf_seite, wellig=True)
    return gewellt if guete(gewellt)[0] > 1.03 * guete(normal)[0] else normal


def guete(gelesen):
    """Bewertet eine Lesung: (Punkte, Anteil unsicherer oder fehlender Stellen)."""
    abschnitte, ergebnis, _ = gelesen
    sicher = schlecht = 0
    for nr, (_, abschnitt) in enumerate(abschnitte):
        spalten = max(len(z) for z in abschnitt.values())
        ist = sum(z.sicherheit >= MIN_SICHERHEIT for zellen in abschnitt.values() for z in zellen)
        sicher += ist
        schlecht += sum(len(z) for z in abschnitt.values()) - ist
        # Fehlende Zeilen: Lücken in der Zählung, oder die Tabelle ist mittendrin abgerissen
        schlecht += (max(abschnitt) - min(abschnitt) + 1 - len(abschnitt)) * spalten
        if nr > 0 and min(abschnitt) != 0:
            schlecht += 3 * spalten
        # Fehlende Zellen: Nach unten dürfen Zeilen kürzer werden, aber nie wieder länger
        laengen = [len(abschnitt[r]) for r in sorted(abschnitt)]
        schlecht += sum(max(laengen[i:]) - n for i, n in enumerate(laengen))
    if not sicher:
        return len(ergebnis) - schlecht, 1.0
    return sicher + 5 * len(ergebnis) - schlecht, schlecht / (sicher + schlecht)


def lies_seite_mit(grau, pdf_seite, wellig):
    ausgerichtet = ausrichten(grau, wellig)
    if ausgerichtet is None:
        return [], [], {}
    bild, links, matrix = ausgerichtet
    # Nur was in der Tabelle steht: Holzmaserung, Tischkante und Schatten am Rand
    # des Fotos würden sonst ganze Zeilen durcheinanderbringen
    zeilen = gruppiere_zeilen([z for z in finde_zeichen(bild)
                               if links - 5 < z.x and z.rechts < links + TABELLENBREITE + 60])

    rundenzeilen, ergebnis = [], []
    for zeile in zeilen:
        y = float(np.median([z.mitte_y for z in zeile]))
        innen = [z for z in zeile if z.x > links + 30]
        if not innen:
            continue
        zellen = gruppiere_zellen(innen)
        # Steht links gleich neben der ersten Zahl noch eine (Pos, Kart), ist es eine
        # Zeile der Ergebnistabelle und keine Rundenzeile
        ist_ergebnis = any(z[-1].rechts - links <= 240 for z in zellen[1:])
        # Weniger als 4 Zeichen können keine Zeit sein -> Schmutzfleck
        zellen = zellen[:1] + [z for z in zellen[1:] if len(z) >= 4]

        # Rundenzeile: vorne die Rundennummer, danach lauter Zeiten
        nr = zellen[0]
        if (len(nr) <= 3 and 85 < nr[-1].rechts - links < 175 and len(zellen) <= 11
                and not ist_ergebnis):
            zeiten = [Zelle(z, bild) for z in zellen[1:]]
            # Überschriften ("# Nr. Ralf Lutz ...") ergeben keine sicheren Zeiten
            if sum(z.sicherheit > 0.4 for z in zeiten) >= len(zeiten) / 2:
                rundenzeilen.append((y, int(lies_ziffern(nr)[0]), zeiten))
                continue

        # Zeile der Ergebnistabelle: feste Spaltenpositionen (Anteil der Breite)
        def spalte(von, bis):
            return [z for z in zeile
                    if von < (z.x + z.b / 2 - links) / TABELLENBREITE < bis]

        pos, kart, rnd = spalte(.015, .05), spalte(.075, .108), spalte(.55, .61)
        beste, letzte, abstand = spalte(.65, .75), spalte(.77, .875), spalte(.89, 1.0)
        if (1 <= len(pos) <= 3 and 1 <= len(kart) <= 3 and 1 <= len(rnd) <= 3
                and hat_dezimalpunkt(beste) and hat_dezimalpunkt(letzte)):
            # Das Pluszeichen vor dem Abstand ist niedriger als eine Ziffer
            hoehe = np.median([z.h for z in beste + letzte])
            abstand = [z for z in abstand if z.h > 0.87 * hoehe]
            abstand_text = lies_ziffern(abstand)[0] if abstand else ''
            # Die Überschrift "Pos Nr Fahrer ..." ist keine Ergebniszeile
            if min(lies_ziffern(beste)[1], lies_ziffern(letzte)[1]) < 0.5 or \
                    ziffern_zu_ms(lies_ziffern(letzte)[0]) is None:
                continue
            ergebnis.append({
                'kart': lies_ziffern(kart)[0],
                'y': y,
                'runden': int(lies_ziffern(rnd)[0]),
                'beste': ziffern_zu_ms(lies_ziffern(beste)[0]),
                'letzte': ziffern_zu_ms(lies_ziffern(letzte)[0]),
                # nur Zeitabstände; "-1" (Runden Rückstand) lässt sich nicht prüfen
                'abstand': ziffern_zu_ms(abstand_text),
            })

    if ergebnis:
        lies_namen(bild, links, ergebnis, pdf_seite, matrix)

    # Aufeinanderfolgende Rundenzeilen gehören zum selben Abschnitt
    abschnitte = []
    for z in rundenzeilen:
        if abschnitte and z[0] - abschnitte[-1][-1][0] < 60:
            abschnitte[-1].append(z)
        else:
            abschnitte.append([z])
    abschnitte = [a for a in abschnitte if any(z[2] for z in a)]
    for a in abschnitte:
        verbessere(bild, a)
    return ([(links, nummeriere(a)) for a in abschnitte], ergebnis, lies_kopf(pdf_seite, bild, ergebnis))


def nummeriere(abschnitt):
    """
    Bestimmt die Rundennummern über den Zeilenabstand. Eine einzelne falsch
    gelesene Nummer wird so von ihren Nachbarn überstimmt.
    """
    if len(abschnitt) > 2:
        # Zerfiel eine Zeile in zwei Hälften, wieder zusammenfügen
        hoehe = np.median(np.diff([z[0] for z in abschnitt]))
        ganz = [abschnitt[0]]
        for z in abschnitt[1:]:
            if z[0] - ganz[-1][0] < 0.5 * hoehe:
                ganz[-1] = (ganz[-1][0], max(ganz[-1][1], z[1]), ganz[-1][2] + z[2])
            else:
                ganz.append(z)
        abschnitt = ganz
    y = np.array([z[0] for z in abschnitt])
    hoehe = np.median(np.diff(y)) if len(y) > 1 else 43.0
    # Schritt für Schritt zählen: Bei gewölbtem Papier ändert sich der Zeilenabstand
    index = np.concatenate([[0], np.cumsum(np.maximum(1, np.round(np.diff(y) / hoehe)))]).astype(int)
    versatz = [z[1] - i for z, i in zip(abschnitt, index)]
    start = max(set(versatz), key=versatz.count)
    return {int(i + start): z[2] for z, i in zip(abschnitt, index) if i + start >= 0}


# -----------------------------------------------------------------------------
# 5. Namen und Kopfdaten (reiner Text, daher anderer Weg als bei den Ziffern)
# -----------------------------------------------------------------------------

def text_im_feld(pdf_seite, matrix, feld):
    """Liest aus der PDF-Textebene alle Zeichen, deren Mitte im Feld liegt."""
    x0, y0, x1, y1 = feld
    text, hoehe = pdf_seite.get_textpage(), pdf_seite.get_height()
    treffer = ''
    for i in range(text.count_chars()):
        l, u, r, o = text.get_charbox(i, loose=True)   # links, unten, rechts, oben
        # PDF-Koordinaten (Ursprung unten links) -> Pixel -> ausgerichtetes Bild
        px = (l + r) / 2 * SCAN_DPI / 72
        py = (hoehe - (u + o) / 2) * SCAN_DPI / 72
        x, y, n = matrix @ (px, py, 1)
        x, y = x / n, y / n
        if x0 < x < x1 and y0 < y < y1:
            treffer += text.get_text_range(i, 1)
    return treffer


_ocrmac_fehlt = False


def mac_texte(bild):
    """
    Texterkennung von macOS (Paket ocrmac). Gibt [(Text, Mitte x, Mitte y)] in Pixeln
    zurück. Leer, wenn das Paket fehlt oder das Skript nicht auf einem Mac läuft.
    """
    global _ocrmac_fehlt
    try:
        from ocrmac import ocrmac
    except ImportError:
        _ocrmac_fehlt = True
        return []
    farbig = Image.fromarray(bild).convert('RGB')
    try:
        treffer = ocrmac.OCR(farbig, language_preference=['de-DE', 'en-US']).recognize()
    except ValueError:          # ältere macOS-Version ohne Deutsch
        treffer = ocrmac.OCR(farbig).recognize()
    h, w = bild.shape
    # Apple misst von unten links, in Anteilen der Bildgröße
    return [(t, (x + b / 2) * w, (1 - y - hh / 2) * h) for t, _, (x, y, b, hh) in treffer]


def saeubere_name(name):
    """Streupunkte vor und hinter dem Namen entfernen, "Tobias B." bleibt erhalten."""
    name = re.sub(r'[^\w .&\'/+-]', ' ', name)
    name = re.sub(r'^[\W_]+|[\s_\'/+-]+$', '', re.sub(r'\s+', ' ', name))
    return re.sub(r'(\s[.\'-])+$', '', name)


def lies_namen(bild, links, ergebnis, pdf_seite, matrix):
    """
    Ergänzt 'name' und 'name_bild' in allen Ergebniszeilen. Zuerst liest macOS die
    ganze Namensspalte auf einmal, sonst hilft die Textebene des PDFs.
    """
    x0 = int(links + .115 * TABELLENBREITE)
    x1 = int(links + .53 * TABELLENBREITE)
    oben = max(0, int(ergebnis[0]['y']) - 60)
    unten = int(ergebnis[-1]['y']) + 60
    texte = mac_texte(bild[oben:unten, x0:x1])
    for e in ergebnis:
        e['name_bild'] = bild[max(0, int(e['y']) - 20):int(e['y']) + 20, x0:x1]
        passend = sorted((x, t) for t, x, y in texte if abs(y + oben - e['y']) < 18)
        name = ' '.join(t for _, t in passend)
        if not name.strip() and pdf_seite is not None:
            name = text_im_feld(pdf_seite, matrix, (x0, e['y'] - 20, x1, e['y'] + 20))
        e['name'] = saeubere_name(name)


def lies_kopf(pdf_seite, bild, ergebnis):
    """Datum und Laufnummer: aus der Textebene des PDFs, sonst per macOS-Texterkennung."""
    kopf = {}
    text = pdf_seite.get_textpage().get_text_range() if pdf_seite is not None else ''
    if not text.strip() and ergebnis:       # Seitenkopf oberhalb der Ergebnistabelle
        text = '\n'.join(t for t, _, _ in mac_texte(bild[:max(50, int(ergebnis[0]['y']) - 30)]))
    # Das Datum steht mehrfach auf der Seite (Kopf, Start, Fußzeile). Unmögliche Angaben wie
    # "10.00.2023" sind Lesefehler, von den übrigen gilt die häufigste.
    daten = [f'{j}-{m}-{t}' for t, m, j in re.findall(r'\b(\d{2})\.(\d{2})\.(20\d{2})', text)
             if 1 <= int(m) <= 12 and 1 <= int(t) <= 31]
    if daten:
        kopf['datum'] = max(daten, key=daten.count)
    if m := re.search(r'\bLauf\s*(\d+)', text):
        kopf['lauf'] = m[1]
    return kopf


# -----------------------------------------------------------------------------
# 6. Alle Seiten zusammensetzen
# -----------------------------------------------------------------------------

def spalten_mitten(abschnitt, abstand=60):
    """Rechte Kanten der Zeiten zu Spalten zusammenfassen."""
    kanten = sorted(z.rechts for zellen in abschnitt.values() for z in zellen)
    gruppen = [[kanten[0]]]
    for k in kanten[1:]:
        if k - gruppen[-1][-1] < abstand:
            gruppen[-1].append(k)
        else:
            gruppen.append([k])
    return [float(np.median(g)) for g in gruppen]


def lies_scan(*pfade: Path):
    """Liest alle Seiten aller Dateien. Rückgabe: (Fahrerliste, Kopfdaten, Hinweise)."""
    ergebnis, kopf, hinweise = [], {}, []
    bloecke = []   # je Block: Spaltenpositionen und {(Spalte, Runde): Zelle}

    for nr, (grau, pdf_seite) in enumerate(
            (seite for p in pfade for seite in lade_seiten(p)), start=1):
        abschnitte, zeilen, seitenkopf = lies_seite(grau, pdf_seite)
        ergebnis += zeilen
        for k, v in seitenkopf.items():
            kopf.setdefault(k, v)
        if not abschnitte and not zeilen:
            hinweise.append(f'Seite {nr}: keine Tabelle erkannt')
        for links, abschnitt in abschnitte:
            erste, letzte = min(abschnitt), max(abschnitt)
            fehlend = sorted(set(range(erste, letzte + 1)) - set(abschnitt))
            if fehlend:
                hinweise.append(f'Seite {nr}: Runde(n) {fehlend} nicht als Zeile erkannt')
            mitten = [m - links for m in spalten_mitten(abschnitt)]
            if erste == 0 or not bloecke:
                bloecke.append({'spalten': mitten, 'zellen': {}, 'letzte': -1})
            block = bloecke[-1]
            if erste != block['letzte'] + 1:
                hinweise.append(f'Seite {nr}: Tabelle beginnt mit Runde {erste}, erwartet war '
                                f'{block["letzte"] + 1} (fehlt eine Seite?)')
            block['letzte'] = letzte
            for runde, zellen in abschnitt.items():
                for z in zellen:
                    s = int(np.argmin([abs(z.rechts - links - m) for m in block['spalten']]))
                    block['zellen'][s, runde] = z

    if not bloecke:
        raise ValueError('Keine Rundenzeiten gefunden. Ist es ein TranX3-Ausdruck, '
                         'gerade und scharf gescannt?')

    # Blöcke nebeneinander hängen: Die Spalten folgen der Reihenfolge im Ergebnis
    fahrer = []
    for block in bloecke:
        for s in range(len(block['spalten'])):
            fahrer.append({'zeiten': {r: z for (sp, r), z in block['zellen'].items() if sp == s}})
    if len(fahrer) != len(ergebnis):
        hinweise.append(f'{len(fahrer)} Zeitenspalten, aber {len(ergebnis)} Zeilen in der '
                        'Ergebnistabelle: Namen bitte prüfen')
    for i, f in enumerate(fahrer):
        f['soll'] = ergebnis[i] if i < len(ergebnis) else None
        f['kart'] = f['soll']['kart'] if f['soll'] else '?'
        f['name'] = (f['soll']['name'] or f'Kart {f["kart"]}') if f['soll'] else f'Spalte {i + 1}'
    if fahrer[0]['soll']:
        nutze_abstand(fahrer)
    pruefe(fahrer)
    return fahrer, kopf, hinweise


# -----------------------------------------------------------------------------
# 7. Kontrolle gegen die Ergebnistabelle
# -----------------------------------------------------------------------------

def nutze_abstand(fahrer):
    """
    Nutzt den gedruckten Abstand zum Sieger, um unsichere Zeiten zu klären.
    Gesamtzeit = Gesamtzeit des Siegers + Abstand, auf die Tausendstel genau.
      - Geht die Summe auf, stimmt jede einzelne Zeit: gelbe Zellen werden freigegeben.
      - Fehlt genau eine Zeit, wird sie aus der Summe berechnet (bleibt gelb).
    """
    kandidaten = []
    for i, f in enumerate(fahrer):
        soll = f['soll']
        abstand = 0 if i == 0 else soll['abstand'] if soll else None
        # nur Fahrer in der Führungsrunde mit einer Zelle für jede Runde
        if abstand is None or set(f['zeiten']) != set(range(fahrer[0]['soll']['runden'] + 1)):
            continue
        kandidaten.append((f, abstand))
    # Gesamtzeit des Siegers: Darauf müssen sich mindestens drei Fahrer einigen
    stimmen = [sum(z.ms for z in f['zeiten'].values()) - abstand for f, abstand in kandidaten
               if all(z.ms is not None for z in f['zeiten'].values())]
    if not stimmen:
        return
    sieger = max(set(stimmen), key=stimmen.count)
    if stimmen.count(sieger) < 3:
        return
    for f, abstand in kandidaten:
        unsicher = [z for z in f['zeiten'].values() if z.ms is None or z.sicherheit < MIN_SICHERHEIT]
        rest = sieger + abstand - sum(z.ms or 0 for z in f['zeiten'].values())
        if rest == 0 and all(z.ms is not None for z in unsicher):
            for z in unsicher:
                z.sicherheit = 1.0
            continue
        # Welche Zelle ist die Unbekannte? Die einzige unlesbare, sonst die einzige unsichere
        unlesbar = [z for z in unsicher if z.ms is None]
        unbekannt = unlesbar or unsicher
        if len(unbekannt) == 1:
            z = unbekannt[0]
            neu = (z.ms or 0) + rest
            if f['soll']['beste'] <= neu < 600000:
                z.ms, z.sicherheit = neu, 0.5


def pruefe(fahrer):
    """Ergänzt je Fahrer 'pruefung' = {Kriterium: True / False / None}."""
    summe_erster = None
    for i, f in enumerate(fahrer):
        zeiten = {r: z.ms for r, z in f['zeiten'].items()}
        soll, p = f['soll'], {}
        letzte = max(zeiten)
        f['luecken'] = [r for r in range(letzte + 1) if zeiten.get(r) is None]
        p['lückenlos'] = not f['luecken']
        gewertet = [t for r, t in zeiten.items() if r >= 1 and t is not None]
        summe = sum(t for t in zeiten.values() if t is not None)
        if i == 0:
            summe_erster = summe
        if soll:
            p['Rundenzahl'] = letzte == soll['runden']
            p['Bestzeit'] = bool(gewertet) and min(gewertet) == soll['beste']
            p['letzte Runde'] = zeiten[letzte] == soll['letzte']
            # Gesamtzeit: prüft bei Fahrern in der Führungsrunde JEDE einzelne Zeit
            p['Abstand'] = None
            if soll['abstand'] is not None and i > 0:
                abstand = summe - summe_erster
                # Klebt das Pluszeichen an der ersten Ziffer, fehlt sie: 4.705 statt +44.705
                ohne_erste = str(abstand)[1:] == str(soll['abstand']) and soll['abstand'] > 999
                p['Abstand'] = abs(abstand - soll['abstand']) <= 2 or ohne_erste
        f['pruefung'] = p
        f['ok'] = all(v is not False for v in p.values()) and soll is not None


# -----------------------------------------------------------------------------
# 8. Excel schreiben
# -----------------------------------------------------------------------------

GELB = PatternFill('solid', fgColor='FFF2A8')
ROT = PatternFill('solid', fgColor='F8C9C4')
GRUEN = PatternFill('solid', fgColor='CFEAD0')
FETT = Font(name='Arial', bold=True)
NORMAL = Font(name='Arial')


def als_excelbild(grau, hoehe=24):
    puffer = io.BytesIO()
    Image.fromarray(grau).save(puffer, 'PNG')
    puffer.seek(0)
    b = ExcelBild(puffer)
    b.width, b.height = int(grau.shape[1] * hoehe / grau.shape[0]), hoehe
    return b


def verknuepfung(zeile):
    """
    Formel für eine gelbe Zelle: übernimmt die Zeit aus Spalte E im Blatt "Prüfung".
    Versteht auch die üblichen Schreibweisen beim Eintippen:
      1:00.652 als Text  -> 60.652
      1:00,652           -> Excel macht daraus eine Uhrzeit (Bruchteil eines Tages)
      59.330 im deutschen Excel -> Excel liest den Punkt als Tausenderpunkt (59330)
    Steht dort keine Zeit ("nicht lesbar"), bleibt die Zelle leer.
    """
    e = f"'Prüfung'!$E${zeile}"
    zahl = f'IF({e}<1,ROUND({e}*86400,3),IF({e}>=1000,{e}/1000,{e}))'
    text = (f'IFERROR(VALUE(LEFT({e},FIND(":",{e})-1))*60+VALUE(MID({e},FIND(":",{e})+1,2))'
            f'+VALUE(RIGHT({e},3))/1000,"")')
    return f'=IF({e}="","",IF(ISNUMBER({e}),{zahl},{text}))'


def ergaenze_formelwerte(ziel: Path, werte):
    """
    Trägt zu jeder Formel im ersten Blatt gleich ihr Ergebnis ein. Das macht sonst
    erst Excel beim Speichern, und 55Runden.py würde bis dahin leere Zellen lesen.
    werte = {Zelladresse: Sekunden oder None}
    """
    blatt = 'xl/worksheets/sheet1.xml'
    with zipfile.ZipFile(ziel) as archiv:
        inhalt = {eintrag: archiv.read(eintrag.filename) for eintrag in archiv.infolist()}
    neu = io.BytesIO()
    with zipfile.ZipFile(neu, 'w', zipfile.ZIP_DEFLATED) as archiv:
        for eintrag, daten in inhalt.items():
            if eintrag.filename == blatt:
                def ersetze(m):
                    wert = werte.get(m[1])
                    if wert is None:        # leerer Text als Ergebnis
                        return f'<c r="{m[1]}"{m[2]} t="str">{m[3]}<v></v></c>'
                    return f'<c r="{m[1]}"{m[2]}>{m[3]}<v>{wert}</v></c>'
                daten = re.sub(r'<c r="([A-Z]+\d+)"((?: s="\d+")?)[^>]*>(<f>.*?</f>)<v\s*(?:/>|></v>)</c>',
                               ersetze, daten.decode('utf-8')).encode('utf-8')
            archiv.writestr(eintrag, daten)
    ziel.write_bytes(neu.getvalue())


def schreibe_excel(ziel: Path, fahrer, blattname, hinweise, quelle):
    mappe = Workbook()
    ws = mappe.active
    # Excel erlaubt höchstens 31 Zeichen und einige Sonderzeichen nicht
    ws.title = re.sub(r'[\[\]:*?/\\]', '_', blattname)[:31]
    ws['A1'], ws['A2'] = 'Name/Kart', 'Runde'
    letzte = max(max(f['zeiten']) for f in fahrer)
    for r in range(letzte + 1):
        ws.cell(r + 3, 1, r)

    unsicher, vergeben = [], {}
    for s, f in enumerate(fahrer, start=2):
        # Gleiche Namen unterscheidbar machen, sonst vermischen sich die Auswertungen
        name = f['name']
        vergeben[name] = vergeben.get(name, 0) + 1
        if vergeben[name] > 1:
            name = f'{name} (#{f["kart"]})'
        f['name'] = name
        ws.cell(1, s, name)
        ws.cell(2, s, f'#{f["kart"]}')
        for r in range(max(f['zeiten']) + 1):
            z = f['zeiten'].get(r)
            zelle = ws.cell(r + 3, s)
            if z is not None and z.ms is not None:
                zelle.value = z.ms / 1000
                zelle.number_format = '0.000'
            if z is None or z.ms is None or z.sicherheit < MIN_SICHERHEIT:
                zelle.fill = GELB
                unsicher.append((f, r, z, zelle.coordinate))
    for zeile in ws.iter_rows():
        for zelle in zeile:
            zelle.font = FETT if zelle.row <= 2 or zelle.column == 1 else NORMAL
    for s in range(1, len(fahrer) + 2):
        ws.column_dimensions[get_column_letter(s)].width = 13
    ws.freeze_panes = 'B3'

    # --- Blatt "Prüfung" ---
    wp = mappe.create_sheet('Prüfung')
    wp.append([f'Quelle: {quelle}'])
    for h in hinweise:
        wp.append([f'HINWEIS: {h}'])
        wp.cell(wp.max_row, 1).fill = ROT
    wp.append([])
    kriterien = ['lückenlos', 'Rundenzahl', 'Bestzeit', 'letzte Runde', 'Abstand']
    wp.append(['Pos', 'Kart', 'Name (gelesen)', 'Name im Scan', 'Runden'] + kriterien)
    kopfzeile = wp.max_row
    for i, f in enumerate(fahrer, start=1):
        wp.append([i, f'#{f["kart"]}', f['name'], None, max(f['zeiten'])])
        n = wp.max_row
        wp.row_dimensions[n].height = 21
        if f['soll'] is not None:
            wp.add_image(als_excelbild(f['soll']['name_bild'][:, :480]), f'D{n}')
        for k, name in enumerate(kriterien):
            wert = f['pruefung'].get(name)
            zelle = wp.cell(n, 6 + k, {True: 'ok', False: 'PRÜFEN', None: '-'}[wert])
            if wert is not None:
                zelle.fill = GRUEN if wert else ROT
            zelle.alignment = Alignment(horizontal='center')
    wp.append([])
    wp.append(['Der Abstand ist nur bei Fahrern in der Führungsrunde prüfbar. '
               'Dort bestätigt "ok" die Summe aller Rundenzeiten.'])
    wp.append([])
    wp.append([f'Unsichere Zellen im Blatt "{ws.title}": {len(unsicher)}', None, None, None,
               'Hier korrigieren' if unsicher else None])
    titelzeile = wp.max_row
    formelwerte = {}
    for f, r, z, adresse in unsicher:
        wp.append([adresse, f'#{f["kart"]}', f'{f["name"]}, Runde {r}', None,
                   z.ms / 1000 if z is not None and z.ms is not None else 'nicht lesbar'])
        n = wp.max_row
        wp.row_dimensions[n].height = 21
        wp.cell(n, 5).number_format = '0.000'
        wp.cell(n, 5).fill = GELB
        # Die gelbe Zelle im Rundenblatt holt sich ihre Zeit von hier
        ws[adresse] = verknuepfung(n)
        ws[adresse].number_format = '0.000'
        formelwerte[adresse] = z.ms / 1000 if z is not None and z.ms is not None else None
        if z is not None:
            wp.add_image(als_excelbild(z.bild), f'D{n}')
    for zeile in wp.iter_rows():
        for zelle in zeile:
            zelle.font = FETT if zelle.row in (1, kopfzeile, titelzeile) else NORMAL
    for buchstabe, breite in zip('ABCDEFGHIJ', (8, 8, 28, 44, 12, 12, 13, 12, 14, 12)):
        wp.column_dimensions[buchstabe].width = breite

    ziel.parent.mkdir(parents=True, exist_ok=True)
    mappe.save(ziel)
    if formelwerte:
        ergaenze_formelwerte(ziel, formelwerte)
    return unsicher


# -----------------------------------------------------------------------------
# 9. Ablauf
# -----------------------------------------------------------------------------

MONATE = ['januar', 'februar', 'märz', 'april', 'mai', 'juni', 'juli', 'august',
          'september', 'oktober', 'november', 'dezember']


def datum_aus_name(text):
    """'55 Runden 21. September 2025' -> '2025-09-21' (Ersatz, wenn im PDF kein Text steht)."""
    # macOS speichert Umlaute in Dateinamen zerlegt (a + Punkte) -> zusammensetzen
    text = unicodedata.normalize('NFC', text).lower()
    if m := re.search(r'20\d{2}-(?:0[1-9]|1[0-2])-(?:0[1-9]|[12]\d|3[01])(?!\d)', text):
        return m[0]             # steht schon richtig da: '2023-06-10-Erzgebirgsring'
    m = re.search(r'(\d{1,2})\.\s*(' + '|'.join(MONATE) + r')\D*(20\d{2})', text)
    if m:
        return f'{m[3]}-{MONATE.index(m[2]) + 1:02d}-{int(m[1]):02d}'
    # Ohne Tag: 'Mai 2024-1 55 Runden' -> '2024-05'
    m = re.search('(' + '|'.join(MONATE) + r')\s*(20\d{2})', text)
    return f'{m[2]}-{MONATE.index(m[1]) + 1:02d}' if m else None


def freier_name(ziel: Path) -> Path:
    """Vorhandene Dateien nie überschreiben, sie könnten korrigiert sein."""
    nr, neu = 2, ziel
    while neu.exists():
        neu = ziel.with_name(f'{ziel.stem} ({nr}){ziel.suffix}')
        nr += 1
    return neu


def importiere(scans: list[Path]) -> Path:
    """Liest alle Dateien eines Rennens und schreibt eine Excel-Datei."""
    for scan in scans:
        if not scan.exists():
            raise SystemExit(f'Scan nicht gefunden: {scan}\nLiegt die Datei im Ordner '
                             f'"{INPUT_ORDNER}", und stehen Kommas zwischen den Dateinamen?')
    print('\nLese ' + ', '.join(scan.name for scan in scans) + ' ...')
    fahrer, kopf, hinweise = lies_scan(*scans)

    name = scans[0].stem
    bezeichnung = kopf.get('datum') or datum_aus_name(name) or name
    if 'lauf' in kopf:
        bezeichnung += f' Lauf {kopf["lauf"]}'
    ziel = freier_name(BASIS_PFAD / AUSGABE_ORDNER / f'{bezeichnung}.xlsx')
    unsicher = schreibe_excel(ziel, fahrer, bezeichnung, hinweise,
                              ', '.join(scan.name for scan in scans))

    anzahl = sum(len(f['zeiten']) for f in fahrer)
    print(f'  {len(fahrer)} Fahrer, {anzahl} Rundenzeiten gelesen')
    for h in hinweise:
        print(f'  HINWEIS: {h}')
    for f in fahrer:
        if not f['ok']:
            fehler = [k for k, v in f['pruefung'].items() if v is False]
            print(f'  PRÜFEN: {f["name"]} (#{f["kart"]}): {", ".join(fehler) or "kein Ergebnis"}')
    ohne_namen = sum(f['name'].startswith('Kart ') for f in fahrer)
    if _ocrmac_fehlt and ohne_namen:
        print(f'  NAMEN: {ohne_namen} Fahrer ohne Namen, weil das Paket ocrmac fehlt. '
              'Installieren mit:\n         pip install ocrmac')
    print(f'  Kontrolle bestanden: {sum(f["ok"] for f in fahrer)} von {len(fahrer)} Fahrern')
    print(f'  Unsichere Zellen (gelb): {len(unsicher)}')
    print(f'  Gespeichert: {ziel}')
    print('\n  Für 55Runden.py:')
    print(f"    DATEI_NAME = '{AUSGABE_ORDNER}/{ziel.name}'")
    print('    TABELLENBLATT = None')
    return ziel


def main():
    dateien = sys.argv[1:] or SCAN_DATEIEN
    if isinstance(dateien, str):          # nur ein Name ohne eckige Klammern
        dateien = [dateien]
    scans = []
    for d in dateien:
        pfad = Path(d)
        # Nur ein Dateiname? Dann im Input-Ordner suchen, ersatzweise im Projektordner.
        if not (pfad.is_absolute() or pfad.exists()):
            pfad = BASIS_PFAD / INPUT_ORDNER / d
            if not pfad.exists() and (BASIS_PFAD / d).exists():
                pfad = BASIS_PFAD / d
        scans.append(pfad)
    importiere(scans)


# -----------------------------------------------------------------------------
# 10. Das trainierte Netz (Gewichte, komprimiert als Text). Nicht bearbeiten.
# -----------------------------------------------------------------------------

def lade_netz():
    roh = zlib.decompress(base64.b64decode(NETZ_DATEN))
    werte = np.frombuffer(roh, dtype='<f2').astype(np.float32)
    grenzen = np.cumsum([320 * 32, 32, 32 * 10])
    w1, b1, w2, b2 = np.split(werte, grenzen)
    return w1.reshape(320, 32), b1, w2.reshape(32, 10), b2


NETZ_DATEN = """
eNo0XAWYE1fXHtzd1i02Lkl2cXco7lCsOMUpUjTFWtxhWU12I+MzkcXd3b1AoZQCxYpDsf/kS/72efp0N3vm3nvOe94j90zOIJtRxBEQr2EBfogTQf6pswJd
lz2J3+tDkHYi4oB/kRf4VQ+CTEKL+DLGzKylfKarcvbvZgTJXFcgzSpRwoA4pNSd+D2+chKCNNr8JuV4VktPoQ9x7OeR8D+O/ngyjzh+Q7sLWPUShet8+YUn
NqwwwFq5o6T9OSuMiIPH3xvrxVz2tF3etmCB81oqjs/wIsgjV3h1BJluXiEiyGzUJC+QHhdscbZM/Vp4Kh9BBvqu8Hdz01EE0S290P1xHaU68gve5N/DCPRX
N4Jsyf3f+sjylLss4uhs3ia8kyukXnONwjP5cwKCzBGW+kRPb/hstjyfP2Xpo9QMtnO+L5rJxTHdGQQ56wnvHnGU4OulI46HuSP9m3wNqe+0ndxhtLqOIP35
GlIdfi+LIOuxk1hTvpkgBCqLhVtbcjl0RQr2X+5/+3fkiJOtiGPwlsnEJ9RP7bKIDI9WUBEHw78RBghPScQxztqY+6LeoDN1Xt6/dQjX3RJ0Io4MZ2T/d8ji
dgThvCu4G8R0ci73BkeFFjKCLOEtrnNJs00IMtO62TrXXI9tJqo+v/8FNV3OVuDEhoh8WaEenKRfgZn8Sp0iv7flbLKnJMGzd7tn4uvINqDpfRzFDSVs7CCy
MDUGdaeO1EZriOODOyKvOLt5EUd70wx0Clsj/6r1hqeyZCYQpE38cvIg+Qhss5s7RL5Ek8ydBM+mb8TPSjXxpIw41kT274gVDsFPE8gb5E2ip1yZLiv/mTac
QRxlzK3ovuh4ePZIYa56ktrrjjEddCdy7dVplIwhjqfuiP6SDfU4BDlAHxUKyUL5tKjh3+h0CnH0Io+Yjhf+bkEQo/KzfxR9T3GwVcnz9D05jWtNIkg8HrFf
/7SPKoLUY7YG2jrj3J216Xj9zGNmxNHcWDe1Lp9qRBCLNERtYqkvT+cuom/YMYubMc+TEMdcPHL+CnhnwK+VWaN7hH8KEqQMp0twbkQc+QV53s88iSHIH+IQ
X6JzkNCOTkZd+FRzWXKWC/wjKeI/hfgNOImDPCa+FFyFvYQxeTPF9eAb5XhSsPHTwf/+8C4yDOY7+2S0FFoYeyYhBnOCxC5jBP9/YkwxxDEKda/1CeMyT3kq
OE/yPsDvTH6pj85LTkYQp/N1zMjcxatvxOclCJtaFHu6NhuwX35DRP5QanH4L1nbiLysMXfhlPUx2a0WdIhBHGtzSudNXFDagjhuu44Sj8W4hQMWl3NtQgfk
lTRch+fvkv+nP6QqPQGYYBUxQmLzx/hyhQueNzl3AHXfF2jyxqzHwASxOT8afuF/Kjy8drLQNn+pIY/YICFIQyliv6N0N3jaGKq1sltq454rkMZfnBUBm173
I/lFTohAHM+ZGKah1lT8Q6fUtKLD7GlmBaxtS4zgZwj9hxUwRllTV2i7LdPxiQkrJQs8kZRsfFl+FI049rGVuJLahZpTQiGZ2H7b3oE5AvYJpETOPwH9OwNB
amKdqRrSYmw7OgfNFh6Bf2yQr7h3Sj3B/48wBVw39bn3p6JiYsz2remtqHs44vAIEfvnEYvSwcfzRLquVzfXMedQlfDlsL/7/CB3jOCE9V3WHlwz9fu0LL0R
f6lon/17FMlCEEmL7L8e382OOHqYblK7lX1x19EddGO8HejnMd/QWds4GOSz6MX0WvKh8qt8ulx3PcgNLiQAH7F6BL9V+XXAMZ2J9vRndYS5En6c1TYMBK+9
I2zHVuA0yF9MKMX2M26Rp1CPCqpgw7ls52Z4PiNH9D9MeQbyDLEv509XPUspshnzr+u+B3GM9taiFGwlMJ0Fq09Mwrrymvue8ba5P51qaZiDOCyGCH6/FRTB
GmbS5D2GtzT3NaeSG4lDsP4a7yGyAH8I8kMMxaUFzEApnd6H92CkPJQhwapixH8cPT1m8Nb79HKpPPUsbRI/g5rq/ATcUqygDM6iJcFTJ8sj/F3Yf1072M/E
cVsd4R5dHFhxJv+/9R2HhU+pCPKR/qQnM9ekrbKHGUH7sxDH/JSqKO0rC88m1IohzlZNI9AFRE3O5yvGJcOOz2gReb/3ArDJZbaJP16Yr6UGn7Jd6c7gtQvx
BGMN/hms9NS/PziGraRY2PzUUUQ/91/WQuCnX8Uo/5BN4xHHJascTPHWEDODg1gV/Q1YKx1dL9YWGGCSRcIl+WD+UKEBUyFvqus0fZWblow4FiZG1m9L528G
/uf6aO3kOGG6fMI0VO4hwKre+/xV4Rc4/zPxdvY5vjQvkjo6GMtG+1FG8P+Jxoj8F+JYHkRhsiSfJ3T2XPUtLPBJRwF//aWRQrf8DxD/HL5OKUt9o3+V0i6l
ZaUei+266UQBgsxIifjvOXMMRJNaqbecndJ6FytdWKNguesU2L+yW/WwKxuC/C53W7K29Cjnh6Rd1canNMlKN3aEs8tyxP6D6FvgCQlEdXFIQU+vLnb2tlx3
EDTSytta7pZTCJFuK/GF6ewfL79WesnDAu7c9+Ry8K+mnoj/lbAfBIzUo58bTmg5lqmuiz5vvliAOLqIy+TtrrJgm5/Zm2w7vQ9j1ZdoVQL77QeY1cDYBcmR
/W8zx0D8W0LuIcqJSegYNjV7tL4NuOW8fFKkhcpgaYngaDZFIv/xxwnnQjnpF6megK9/o/nLUqcL/H9bratkOed2YzwmUZeNdRV4vviYv+9ZDpGsNnkTn8lM
WrrC0z1xS+AuU9EyHrB3Pup/pfSRgLGeSZWIUfIp103DPK4hOQHs30wob1pjzgCkL+feU1Xo74TvtKPYaL0S11HcBPZpEJXv6+5GI8gDfIS3puo2YkQRV8yz
HOxznj9PZBLvYf8byMdUIU4oJFbLYizIwpuI0+D8O9SI/SdrL0yIQyVWiKis1ULceWQvrBqwro2/g78jUA5x1CBXpBHkNmUOfQBLI1pTL3EL+D+dE8FvN/4h
xLj6xFaBMTRGdyX2okob94JFb0iy8YqlDcTWjkqSaTP2Wqq1pjQ6mCO4GdSJqqAxMqJ/w5bysYjDiZ1JnkF+s5R3t2Is5AzARp7UxjIOOwLcMsy80njO/Lpw
A74bzbB2YI/So+ogjtNUxP4B4SX4WEV6kieX1C2PciqTbYkiwH+IH2t+h2qw/2mmioUb0CbCRfp2TAFZA2vOLAP/6YBF7LdcbAhIHsg2ENKZTmY70Yk57zsD
9pnr22DqmVMePLWTeFD5l1yJFbMVo/Zx1yz5DAXPt0Til+OUWjUHslm2KL8N+U6hfJ3pj8kZCYjjpfuS8ZsQD7YZmTxZjqVbyS1YklxufaaMs2ZDfDojR/ir
ZJ27YI0D1rV6ttRYua0ZTb9KbeMQR2bhNUOagEOkiPf21EejJywMO45fxBjxP6zj1yCIVYzoLwGj4Ul22239grhQTtC6m1+qKeAbse7HwgFhLvhPe2mU/CDl
L99E648m1JpMBlgE8u+dFSL2e5ryEaIBw4zSTooz+OZCUUKRpIF9J8rrhf/yHwN+bbLX5BQaOc8YSxo1dGSCqaAP4LOjK6K/cuRjyJavWwpcdVO1jc19z93F
3csKQb+eacKJpcsBW3EpU+ktsttdmPxL4su8X/g5WU7wr3NS5Pw/Me/gpweoyU34eHcd7x7+cN536xBHY29VeW5OmKlnyxpVTzxVUEKr7TXSy/iyhkzYsT1y
fkdrrCN44za3TRnqHGbq6h2BteDt8MQqwmAl3Q2xEhlK7qWeFuSwM92HhCm8y14HnwrY31szcv5r6iaw0efCXJMRt1mus3eS1+sbYW//ia/k4/mzwf5NyDys
O3m6+Azjb67KekdGs9SB5ycoEfytkPdBjng0tT9x3tMIG2G4S8coZYEbuos2b0Vcg/2/ZH9gC+m7SqYppTCZf86sFtYDPzyOxA/Eodsg22lM6mpp7ZX5A/6A
O4o9BXy386IERw0BL/mNrYu9ZVXlMPnGWYnEyH5KOiDmVjT+dPEDRhGWeCq/F1+ay/lqWPfgvSA2foo5iT4jpwB+TlAPiL5MgXLe/Jj8iW0kfAQdI0guH9n/
OOEcrFGB9Pm3uJukdnF+o6ZbghC/juep5iDRAfyHcjaVS9Kd/GuIUgRrZ+QT1DzQ+M9R/62mvYTT1iK/+IPelvi7rD3M3s1aLuJYyp9C26EOqE16a14xnWHk
S/RdepD1iaSyGuAjMZo/n3INhUz+Ff5Anhv/Dzqs4F+qlfkmIHqAXCH5KVoC/H+V843bjk5asRJ9YJnCtiLe4tOAHxqRkf2vJ9ZAjvuWRDMpqrbxiak2vgQ9
D+e7JAjmDPwz2HYC8Q/5l3qR3MzVlG9zO6h4aiRw5wY2Yn8nth7YKoNNoRsy2zGBaydZlLUgv1z+zlwmbTCs8tWWis/3C/Q7toLY0f4LtpgZ6kcclbiI/b6g
y8ASj5iFuGR5bLxtn6UNCuaAbkcrFYmq4n1gqXF0Rype78E0wz7iU20XDCzbGvBTI1J/OrqisZDtNOCWkdM8mySrsZ4WUqAiQFipu+mg0BHsdxEbYPxH6If2
Y0oaVVuQD7FzQeM/Rv1/asqjIERh6yilk/RaaaK4xLvaGKjI8vjknEtC3XD8MV7Ju8Tv42dwd7ChtsrYKDYT8LfPGZFvRWmQSb5l6oh71SEy7ekju5QxsKMU
ZV5qTecYOH+efM1cRjzlqmD60Vgau5kw3X0W/P94QUT/28jp4P/90TGuE6lVKim+l55q7tpg3yOedcLBlW9hJ3NRiZwpKs64qv2qe9hnMqwM9tOi+fszchFY
o5sFE896H/r6VVX5Yb50iCj4xvFChisTPHEkTjIaXz/3sNaSf2yd4lPErYCPB55o/eT+DPI1lbGpY4XhVVR6TtoY1QoWzSpYviXeK4L8haQsuiClGbOM7hi7
iztg/V17Cf5/C43Y74K+GvKXdtoloSlTGe3LpphKBRaC/Sq5J7sd+GtAaWHyVkr3JEkVTEk5X1EPVsIfBI25FkXOX1sphGjwWjgpU9RX6i90PTVOjYlFkD2e
v3w1GBPwzxfqGWOgz+mL8aPOLEMa/tafBfr3KJH1N6q1gaO3obX00avnky+MO9hDQhnA5n68TuIZ+hxE4lLEOqwdO0Gbws9NO8kr/FylIuBjjxpZ36rnwxpv
jX+ItGeLM0PsQtezJALqe6L31lSj90P+WEIbpPVnkwI1ySK8Gx2vTnUqEPGeKRH+Tc+dmYc4GmItA6Rvs/DWv5MpD9kG4niDLtxymYD8F8G0dv6H3GtdZ1Hy
o71daDY1GhjLkBbBT7L4TYcchbwV2Kts9SzVErkzzhWwowMxp93nsEZwklXafH0xSfpPswOJm5wjgLO/QX7yBIvYf3dBLLDZSzJXW6hMMgzTynF/pVwD264V
t6Hj8b9gJyuwS+gS4ZzpH/Qfi9c2wHgdvwK6iyUj/Bcj7AL7PyO/Ym0sK9Paks9SJ2ctBPmQnItVJq/CTt6zBmZ0sDX7zZCh/GT9UNiWuREAxo367wByAiBx
NFuSm4HmmR7YH+rlAs1AvzcUFltkhErXMS59Hdc5OMqayI2Rn7HniM3snQDi+MxF8Fdk/BU0OY4py9H5tTExwxdoFDoGiMhUu5DHxa2gv9LW+1ys30b+Rm3l
B6SNNRcxV0Eim4rofzy9DJi0Nvsnu0E8ic3hFmhetQZoNE7bafpObAHcPp0+yV5TdnkOcFfxhexVHcVJ0JjVGNG/B68bghyZrb3uBb/W09bZVC3SOgE2ktX1
zqoiYMtRN3WquYvwp1TWOpVMtt+pzTOvQH/9IvWX4wa2GX5qTM+Rbyln+JU170jF1VmgkX5qNWOa8w7srUCuhbYXfyv8Ypxm+og2ip/tvQH+XzLKXzf+5/8Z
lhfOV0Y07rAv15fmHgL1xXxvPeFSJgueMhZjqP1iZ2qCmqNsRnXRacoD+Tw1wv8tqBJw2nWm5rUyKsxQzviG+WaJj8DrdhIByeADbnA05K9tHk19S7iv73YP
sO4VTcJs4JfjtSP6267vLYIuBL8/8E5a6ulikZhx+oR4yAuN55MQeRN0Ci2pqz1f6XNCA85D3rVfS9ytPoP8qBsVsf9zfyror5uyJ7SK30LWJ53cf4FM4BeF
x82PURWQdKfgFJpJ3vOXpUPoBHScuMPfGc73IWI/5IAWB/ibIy8PeHNKMtXxHcxy9Qp43VqLC53BTIXYsIBuRFehBa0HtlhZ7c73xgVKAnd+jdZ/Z7Ap0H+4
mbRT7JBayliKbEk/9v4F2IpnbUadaQJM1j33SMFv9Gv/O72up6+221RSvQ/r50br77okAj6mJywSfcItX2lFor30fJAfT02LX0xXAPkR5iZ8A1+zUN1ABeNW
f6bi8m6B83vUiP6Gs2Fvb4VlCyv00drHQL+NHvYoRN3+pkfG38gCqBJfyFc8vGVVMCc4rvrqAK0VEdMAH6+i+cvc9LlrEaQL3d44JdDVfyfQQTRyA2FHgcKD
SaWJN9D/uR5Xn05SnmobQ4/kp9JPxl/YiyBfyEfwW9GqgiV2MqgtpH9UHNI2Po5KA90287VJOYXPg0x5Jh3Hbg3y3h+KZPWb/CvHUqA7ZIMxGr+t5eC0YyEz
rydzUr24G5KdnQvcNEhwY7HkW1hlqG011zh4kqnp3qc5+FfkYfqkHxiDjsj/znQB+51ixnATYvwxb21D9X816K85HkkppjqW67BSt/S1tsQgY1tgKq5Oprta
rPR+8P/N1oj+PPiAcLZC61aXpR7xPGN14FzgBESdODUHe8JDbYIstt20rw2+Zr/prxU82IYaQY2GFa/SEfznsgchRhtpt/1Q1nOqtY0KVJZ+h8+r6Zezhgm1
QJOx7Cp7VqheYWv/SPfl4Eh5V8Fg0H3VaP3yyDYSLCnRD1jHGival/xDXyPvBfkRmlGgRRJWOeZryV7UGxrrxg31zJGupb0jiwEq/hf/kHAeVAty9N/JBaaq
pvSaVxIfCbsVH3jtNMUiW53NwTb75cXoPvFO4V5TkWkPqsTU8Ybjf5OciP3SqSn5iGOKWXdy5k0ppX31fDZ3M/h8k+8ofzX/HaC8AuNhliuzYzrp9xcUZ45U
XJo8BbD71hPZfxaaBT7exfI1Za04RgighVKe9BBq8zLOVPcH6Sf4rI8mqec43dVIzxdu25oH1sf6oCo+HO3fjOQnbocolvK3PlbpIDLiMxunvveFGaWyPFEu
DrbZXtDYX8QVBfCM6vSk9LhQQPgdzl46yt/OwPZt4Wzr9tb2fgudQcn2XaFM8M9WpsmYPbc3aPotfkKoRtT2k8x7YYyrp/5MngCoTongB5msvQZtLZTGBc3K
QUsRNY2dp+8Di4aoS+afCTfs/xaZSFVATYFRFr/6xv9ZmaAUh4qXj+av/6RCjHIkm9opxbV+KTi1i/qjcAJgqzg7JfkbNRSY/Bm+kYjPHBDgtNnCYfWo1lw+
WAhdNTKy/15sJ8CIEZ3rO6XhPltBfkoCOcIGiKQeGXtSv8L6f6Iv+fHYHT8WuGmpr/KB39avBv1Mj9Zflaw7oca5hK0Xbf4e+gftfNJI6ivI/029NcwgJMDW
ZXcjHSEW+SmpL9pRcvivkV/AqoQekR/JMfCkfdRPmC+4IGAPVOQf0uWgo1IR/5vg8U6wfuf1xbQE3JF22X/d3dxN8X+xnwF/7/wR/Jxn18P+t9DFbA4/ETyi
1zVq1hlgmwQUtaTjR2AVlrzHjOS/5J0OHt10UplMziQTQCtnIvkLUs5+DGLkc6I2N1ifo68xxvDz2ObwxJKGhtQWPAVi23BuDrvIPy2xi7hmy1thEjUbfwy/
vUVE5M9zLYBtnpN1rQPcB7xloc//T9KfgC9rwhiqn3ESIJWxf7LqARu7xl+oXdHi6V+NY2FXBBex33jyChFm4R62v/BphMtOBM3aeYj/A3gOO5RwFfL3CfYJ
GRnbBrEPirr7h2zXrXRBuPYrx0bvX1jahjj+xlPSn5HL2XX24cHBvA+01khZIGxzDWLCuUHfjGCRhidsTdImb+PYVQoC8s/RiP6TrE3ocI+plv0b1YOxsIX6
DHke6PaA0lD+wWsC+fuyixqkEVgyGeebbnGTqCEH9jcrKn+Q/AXsPxzvLOyj3qJn0qr6SshxgOil8iu5gXME+P8NeR1aS5rm3mG6Y1qLFtap7f0D6oMlayP+
+xu1Evz/N7PP2dScYXB6Ba/NfQHwRfJH+FnOpWClYZRgOWFISavrH5RWKb2Ces14ALTaxRvhX68SgPi7ynBELSa0lFBiL19O2g8e8TLxY1YH6QFECjJ0KnjF
Oll4xp8wjs5Yu/WUpyz4nhDFb4Zi2AkcaSoI7RU2eUooPdJpdRh8Nh9l1PbyODhJvj9la+mMK3pcvQdcr/pdt73iw/c3Y6jo/c3WX3dAt0gWtm9WmmN9TI6M
s6F5oJs25Ga8vHwJLHFevK7n0S31mdZLKXuMUrC8dwbg63s2gt+L8ljYf1k5K2BVU/FRFqO9RGAQaA1jlhkZvhggxUt9yT/MV9S6CCfFz/pIZaCrFMjWiNjf
sYsIx+90w2mtmTbOPCamI+VWtgG2urMNM3umbgJLiuTqQhs1Tp+lbDKY5OvKB8MU4P68aP39ma0H9u+avNdrD2RI9aUM4WJqU/DfIro+etpcDCJVCeaWyLI7
DDvR6tgb2aXfIENwf3E1M4LfxpwATFzMch8v5/+g5/tyChehpeFGYR19LC4ZbQ/yg0xG4Tr7grwvniE0cqVWlU0C+02N5m/fsW447SIygdvlrxBcrOzKjWPK
gPwb0oeORZEQWBhfz09gD1hPKikFMUxn5gtTGazaIBjh76rWzWDN+uRe217tRGiKOsEz0XobugYr6ZFEW2wt1LZf+IfmoWwFmw29bRxCd2EfovHAP4ZAZP1K
bHHQVinMbZO8CaFOvtLoY6sI57/FnMC2YDzgbwZ+PnUw2p05ZS5vPMJU9Z2pXR2iQsD3//5LABIO4iXQbGyZ3IEcaPoLrQVPTKTdWInklpBprsAf0d3UFgwT
WCXukvqhD4UVgP+caP/CmNgfLPGXMZ2dRgfwkpxRzcf+tITvtW3uuRueQCdQsf5nTy9iLPtD32vnt3ZmL8l/w9pV2Mj5OXYe/DVTuIP9lyzLbbEtVfJ934F+
GyfUza2SWxp808PszKiy9ee0DaGy+uHtp7gd2iLgLzUafxLsKyCafES3WmMYhRvOjdK+19r6w/2LGfK6/CtMuNO4njmib8XoBIv8jZ9GDBWocO/AHJF3UVnw
pN14rG83oxCpxnx+mdAAbPtOTFMY51uIUuWU+WgVqVJulnGvqRG6s1ZJvjJkxSe3RPirNVUb6se+5hWuj5Z+hg/ebh5joQz9xWPes/zbzD/hSfXZIuIHvgKK
hvZ6k619goHqP8L+vZH7L4c1t/dWxNHG6OfbOkvJXjJRGciTsOqvJrraDG9r+MsKgUaB4rY+2ABqqHtdhr79k3YDsBuuUcInGKK02gnVaGK/Ir+xY85ISzv7
G60x+K+VLCPOkFqCJn4NbCp6bZ8Rm16vCZ1TTywKKIVgsV9MkfPnh/K2QYyX6m0l5VXO9mmr7IXBj/B5H3q1paeyG/ijbErJ4Bi6k/iHNXVLjLRVWyh8Adut
jeb/b/x9AeNt5KRgSH6C/5TYw1ZPjwGtd2CXmQcp74Gpj7A3C1uyNqWbt6abCvmVkanXQT4xwh+OE0mj4CaydqIip/hro6OSVWyIHAf4zWLr4HNlCfjjHPtQ
S6HfGTuIE8h0v+B1k1Pg+Rui9W8XtH34ttudjd/x/yX3lZcbSiWcAf9pybQwmYUX4L9dzQX6G/YjXdr5DUvLFIkNrBf4o7svsv/LFdfCaRnnRfIXv+zfo4wj
pubIEH8Pk51rbzJWBW4LYiu1HLofe90yOq0WxWPJ9Hng7urR+qEV8QjY+jnWmXmg/RTsr1ZEy2JvQb4rXRwrjjYB+Ur8Qe9buqG9jmswfpTtR/ei60L8eeiP
yOtYLzjJPEtXW215VKiE1pfqzrnA/zbBPWEVbB2whFEZFt/KesEaR5SnPrKlOLPpCKzfN+L/yGbLCVj/ZMo2fK4xIXRR9pkKrGX/5/+78CNoNugv3oWrk0iE
WkctwAq5Ie7vPMXA/7pE75/Gkjzo7zKWz8eaPqgmn4dfhIVr+/LMG/JhDQwiyQfLoMTlvrtkz+RfU6zJ75K2qR64fz0fvf/oJ00BjijytIJe7xR0JQn9BbI1
eNQTalYqKrwGTc/hH5JDpAxvabUsWl/7O0f214ATr4zk73BPDJUcYpTd8lXiDHsT7ifqel1Q36WTRSkjXcDyDo/4H31Ou2jYL80UDwdPuv7SL0F9MgCP4HdU
ciJo8nJaLMw1zGWdVHXylVADUDvO84mfnDsUzuYTzrPp/nbkKOF3eZDmca4RHcBfmyP+79hJV4VOQCnckHyHIUgxNZdvKtRUwvM1sKP847BLTpuKTpNKMJ+T
ugurE1/EFPFG6P/0dUfwK5ATs6H/Ywi5hjGjkhbzKzPLF1QF/fZMPaw8z+wL/FuZrUndkzalVgo5hSK6QnCWqyXovmFE/44cSgOMdDYNTr3tpOVR2CElVAC3
to4z5sru8b4/YScif94/ks1FPzM9hc4Z1bY30NoBfuKj8X9hYTrE73O50wMdaw5wPrecYcbJmSAvEt879/HLAP+aZ2Zwun00NjOjnlHJOBQ6q86D3knz/Ij8
g2A54J//xNchROkkqBTFoYE2kH9LbHVSkObB+oc8f+if2K+GM+hgCfxZ8YtZoNXwZEhY3qX4gE3rCkeURG9JvOyGnQynfQD/fsSm+N5JUFs6xrI/KcWJ/2KH
5H6Se4ckdJLLCvg+G8nfHcvQ2hBJ8pOXVQ4oTy1dsOXEaxWD/NnLOdHN0iuwbQCvoGyj46wyOUjur53GWlHTAJ9ytP5N8myE+JuYOtDTQrggX/VVR+/Jp2D/
m7nz4nBRg/PvNF9QGS6Vi0up5XyhH0SPs/eAP2Ii/X/HGjEWTvNTrar0NqW836idJh7jP0JG8YQK8FWSksDL0tFmaiKXgI0z93WtSHPgE6gr4HH3o/cfK4n7
cFtQIuEYU0dZ5Tfp69gLZPhG/z35rnKGCYX1G1h+tnRkSrGrfDeFk86FeDl6IdRPkKP+b/0eeEPw1pdGji1b53rggN6FHMsOAv1dpHnhs2kCxH9OKoYlktes
GFpM6MnmsDzaEFY8Fa0fsrHVsFqScxpdiXkQ2Kn2w9aw8/93/hSpP5oH+i8U127pT/zMrrAIxlzWRx//340l3FH+D3915OeA/yf52zbdIP9S7qMTsPfUQrDP
PYbD0C1wt+aY5zQYHUxlNockMMy6Uqqm94H5l1tR/Q3gv0L+/4O4KZti+uSz1AIySPeDHT2m+pvWiTdAU5f0ncp2CsXnGCYT4+h12vcBFCyWF+lfO/6TLkEk
PC6vCnQm/6JemudxScm14Eb+AZllKsYvgSplQ5DS53Elk9bbdi3N4R5qN/wDYcWZQmT9J8GfwH+GOf8o6k4MpfoU7LGXFG5BftQN3eNeln0GUDZJKDB/9E4j
K7PXxAKulk5JsfD87tH8ZXfBebBEbXyYfzZjJnvhs1FMeQxnu57/g2DNN4D/b9Famq8LF5iXxiX8WXJITAHcwCHIU1dEfh6WDTcJKcbKvjJM9eR0/re4fu6V
cDY9rYnyKmcVMPWP1HVLnvdsdrNAWXcbyhiog7eG2HNPiMjHM/8BRoTYJ55J6zLE6bVPq99q7Q9P3Rnu8SrfFU5ZjKFlYDvGzYq83T5r65eUI0LYKtH7J+IK
+G/I20kZld8rdyfztzZTNoD+B1h+5BOE2xClBrC18wajrchn3IWlj1ghlC1UhLVXR/rPSH9hayBcrVxz19F/jTti3aQd9f8O/tWWaoYukgYDfq6zbvW+eRTb
I6VQCeo3JMK9EPxjXCT/dpQV60I1msQfNv3hm4OnMx5fD/9uwM+fLB/zj9gTnt2ZPe5qgzLWt/wdPS/QAb/umgP4FiP1v6M2ZAkIMi/HlNXIG2/ZwfidM/wv
IX5v4E7yy8R2gP8V7GBhIDPUdphdoo8Klcfak91hfyOj9etQ/gmcRjJNIjDye9+/5u6GOP0YrH+Xy1cbixbwkra+RyQqNWRPy2d1OvSA6cMuAP/wOyPxL4eZ
DDvZZH5Il6Rx+aD+E3NdHAvx5Soj65TlBsSmzUY/+6N+ihzo369XK3pC3qA2Q+7zYzR+9rN/BTTbiDnsO6xArhIYTi0lz4HUSHS3fpAI83cLqaJ1uRSwjtVH
BlKKUrg19I+w4hgtov86tiRA4kn8uPU7LlMbpjY259HdAb+HiSaB5WgZiN+apLAneMq+X7f4L/knWn/BK8CKFSL5A9LNWhcyKVfyTBtt9evt9I2GDVwZPBy/
u/gDaEfA9jpPH+yx0cye5Osri1K+I6DBCftvEO0fTKBngTV2C4vZnuwHpSaKkcOpq/Cb5+xW381aq+CUB4U/XR/S9liLjF98ZuYBU0PfCNjJjPZf13rgJtPR
Q9HJFWwJ71/4H7iPCpLhiaIB3m7SKejUwP0+zE5lsjP4jMI2mO4e7p8H+0+PzB8iNbTSkMlWVa773lkUMpV+Yh1NN4X+UwIxMrW4VDGc26hd5Blc/4Q1ZFJ+
UYXmuQMC9+H5+dH5k6b6QNDELpcUaCJvJ/vnFtm3m7bBsxX877yyrnaAkvp6MaUbeYhoQCf7jnNZxlT5DvBn8Uj8QnoGp0AkfZDWwH+LrIZ1cn6ml7hdkN/0
sgzlK+SHIEvopWUaZwkc+7uJFIZS/yW39IYzhs75Ef5sh/2bCdme0eGbQf2TEs+fTe1TcAxOvcN4Ru7kegOd2PHYMN4udDdb/NtTDOQIfxJzNQ463tH8qTpb
CPsv6ZqecsFYmi/I667fTtgOsS120yUpj98C2J5o7Yef1F8z3WVpg5n2hPJoO9jOG8l/HK/pB+BjZcR/uQ2FFcxjbPGhzjoF/vkwxcJnSOH4f9begeiir2M+
WZMMLakhwf3OGPhteLIs/A/GPwGM9PI4uUGBWiYuQw91LTJA/ToTL8UmS89hb4vtB4h/pH7cS7aOeC+1SPfE9gR+NEbvjwllIch/755PtZTH4H3te/Sc0N/g
vy/p3UQLsTV8lmd/TL4RfueWcAZ1jHYy66nUemOYHyLrcypk0o6G7ljiEbGcZK0h/3chJ/jnJ7pD/FHeC/zThMthJ+tb2M/sDf86v5msgv4G/PaMiaw/ngxP
EhrRGdQdNoaoQSzS+oY+Ar7i2YpK54TVsP5v1ql2S4i2o/4fQ47tNUzT2ANw9m/R/rfXPghi/EWaoarbKhl6LZql1gpVBvwsZu2BELYNvHQc8ypjzdYt9mJb
ixUd23HQdohlqHDHLnp/kRHuX+VQfe2PbfXys/ga/vvKDThROv0lOJ3KC1eqWjw7wt/PPkkbGawausrJ3AiQLYrmr21syWR4/iHAlk5v4Rur/uwTC46B/Csy
IXSHPATyOdpw9p1ez/Z7cFnwafAqc5vuAfaVI/NbjmRbJfjpj1QzW9o+yfO+YKxYnzgF9ulOTQq4sOZa+CbxBXPUyHGr9c96HZgQflkwnYz2P2EHdrYYeAMu
XWSvsmWVtqYzzjf0TthRLWa63HKjVwx/5iaq0525bfLv8olUjtiolA931SP+j2jkG5C/pcRytahznmXkOO4aW5MITyReyf5Z/gRTonN0Vj9tzmE/CBOEz8lF
ZFsd7IOcjN6fx3oGwPzhLHU2vdZwjWDoXK43q8GtxW2sffwJ+Tp46VP5mr6QfU6lMj3yX1HVksf708F+f/gi/tdaoUFb9/gz+gp1O3YrSbEdwhdAft6EPGFc
UNAeouR+sS6fbJxLvTbcFfzMM/K0EoT4Wjo1sr5PHQB3zHWMUyWbYXDKG9NPlJRzDk70FKvlfp23Gm7SNirFM9O9q9lkywt+I7nQ2L/WFtgVlxaxP2ZsDtlU
XJzZ5yGrppTyeAzLXEVwv/vOxIvlCs9Db+IU9pdxl/o7ejcw3csqf4sV2cWw4qLUiP0OcfegkogVNlB3sdf8q5w9/k/obPD/B0mSfIIfCiy3xl6f6Rq6jtLK
e0GSU0J/sApE9Zt0JH/Ktg0DjF+Tp6ZvVn3ocPvr0DLVA/j6J15KnaaaAb/1Mm6yQ9U84hH3L0qQZKg3thH8/0S0/z+FyIf8aRe/zEYUjSNeZmSHMrdWgfx7
QJLV2kaZAfFnmX2AaYrUhmvB5rjXrLzr351WHn57honsv6n2iz+cRZ7lpmkGvGZ6YuBK0Rjw/814Jaaf/L9Oiq0cExs4YD3InJeryruVeXIxYPxeEXlkaD7M
ODjs0iqKoxjiX1vdUPPQDCY8V/LBM1OGu2lEJXqj8Txn7cQO0Drp31SBPhe+VY7Ov83aNBv23wrr53Nwqfhh72y5cwDmR5GpZG+F8CYCNnQ02+YNDreP8s8J
zto+lrrG1Yf8oFak/4TY7ZeB446QLfAT9gR8vthJOaP/CloD/Aevo3uByUfA3fUy/TLXIf6xf65elfvVBvkNsjEq3427Bp3gkeQbXUlvhY/TM00fpYnwxJPU
gtArqg5kgh+CtPlPvZfdjfcIOrBK1jO21myY9yP2m8GdgpO0xI7L7rqU8aPSgy/lY/3h/kOFov+onZDpVeaPM9cDqvWS3xXYpfe2lqfOQHwfGuXPGtwna3hG
XaI72DPxWvRJJVbIg/zjMdbLn0yMBC+l/B75s2U5/VB+r65BY9CqsVVAfkF0fu2T7Ae2eyzvk+qwQz3lyVl0JawA/GMIaZMT4v+FTNWqzIr7QGynhmuo/sD4
hC6UFwE/TInM7yGLk4dBNtxemcVMxemsf5hBXBPOAvnBGeowf07JACZqomzRDsHs0wBpAH8F7cNNVsYAPsMzzuHz+7wH4f8uqTOsX5SHlgk0bZ3BuMB/1lqO
EofUt5Bld+KtylZ8G/tJGypM5JejRUoFOPvY3Ij9TyXWhzNWkNPYE9r5qsMKUBvL/ICG56O8KFMInyElvB+koHieWSJ8lQd5guQWjwv8e6Qpsv9JBfuBDXfC
pN1Pvqbeiinp2GzyEPymPSFv7Jl/F570TTnNa2l38sZYapmekJWIcfgp8N+N0fuDEcZH8NcJ7qXSw/VDjYtgQtyfF75fL8qt6t5bWAF22cf4HTVYT0drhdLE
X/wvnSpTEvSzPi06v25/7gxnk2+5FdhcYVHSSP9Aqj90TVsZPsjrRMiNHdnW+9bYUDwxoyhbvFrE6bL5Jjy/kIj4T/f0C4DR4Vrt9C9yo5xkLjM0kIgFbtiP
txRr65/gLYk66W9pv79AnacfIE/ntgqu8cHsrONoJP47QlSSGp7/aWN/FpLJb/ZioRb+LYBP1t2WHaItg/MfYl6aa6E/pZ2P3c9sJ0FWCfdn3VH/36hawccz
9VZsjP4vdZ6bpD8PDITPRhokao+aC7r5nWpEb1buU/+ynZiO8qOcQdJyiH1TzRH9F1cXwPqZyh18DGkmllZtqA2Wj0HUaG1MLSTVu2ApB7WFtaku8jJ6tfbk
UINgTxIqXuQOGllfY+cC/7CGiim12TH4Xu2YOg57APlRsnGbu7dUHbS0QqpAxmscdVz+O6V6oCXWkz0H++sV7V8OZHqA/jLNR/iZVg116Pn8ZSIAT9RrrpdT
jP8B0qng70oZ19GUD/T7xBuMNa3Q+hT0sybafz6ItYLVcixfg0ftZePtgReGE2l3Qb6W8aZOUOH3V/72ny54oKXhaVR7tTI1R/qXC09VGiLzN465XD9Y32O4
pl+zd8beywx/1EWDfFn0hv8xuQ+89Jz/joK4FaKasa68j810XSfLk+H6KBJ/vuQ2g2g0TqzkL2nTiRpkJcwoQ22CrDHNkPOJluF3a4J3/HO4rPjcgnuuc+w7
aXrCZTh7u0j8dZzzfYOfXogb5Bt0J+dhr4F7TaDwxHskwu9LmQBdomT5kOFqjTb0/MBZ9RdhCnVEXgJaqRyZX0Pq0jPAGv2UihxnnGQ8SQW4H9mb4Fs38Abe
x9DLBqS7PcI5qgW5VRssoPxR9h8xBPs3Rev3moXtwvMPynu6ceBZ5g/0fa4tQ0HW/SuaQV9WkwEbU9Ha0kuqKdddqy5W5gdRI3wwsen4Mfr+VDXyJlhzrXzZ
1lsf5X1DDuPWkZC/ODLJKcSf7uegibMpDjXbs5pNFbqqTYjFTEPLbeC/WtH+FQENL5hG8VVkxzh7ibUxen0C1Rt29ImYnE04VwJSk/W6Imqu6OlqnGz4CX1D
liTD/vvSFLHfFPMpOL/Vo8qxyfFGr/co/mpLc8hNpiXV48c7ywPK76SS+BHtaSymX+KT1OZxl5gsYMwfI/WnY4KtC2RLy7wmahD2I38kb5T+HxquGg6nrVEG
CG5AmcW0hn0dZOVy2/v6em+dz8w1a4Dqn6PzI+0zFgL/u5RcewWlY1ac2NyPWhuD/vYbk5VSegbI/01ds+TIByTSfxU74K/nm6e9hhXvEZH1h1A7IZp18/9H
j9CD2F7zY+UoCVJIaUwwsfofgI3s7EJyA1Un5a30jWXwCwkzdD+g+lX0/vCZxwH1zxL/9JxEvgm1CjurtDZ2B90WJjTAB2ocoPRX+VXsYKIv+RF66DZqlaWj
Ggf4ISP9C8crJVYKZ3H10S5kWdKkfxLukN/Aak2EJ1nD1TfgaZP07Zod7+aazpTjVkjvAqugiw75beT9QWSUNh7YbJr7gfoDVY+0htZiVdkq8JulriUxFLA+
9I+k8cQndRffQKlE80Xd/OcJP2ilnSEib7RV2gT1k+Vv8wPWl5IevCW/4hiQ/+DNdVaOWwdI+iCuxKtqrfkJfBuqXqC4vwPdMtyxj86f3LKVgkxuNPbQspwt
4nv4bdpppgPkR+89xT0jiXT4SzxglcvwR+V/CgZjqfxNqF4F2FW3SP2ElGMMoI091RyBUlxxtK1OEC+prZC1r0776mtF/gFZ/sjgIX0zzbgv8+0sZ7nd+gdT
J5DPjc5vlZE+gP53ehboCF3MeEtYyvK+Q+B1VbAq7te4HZAwx983Z6ZrSPmJOi5MtjR3L+KBnx0PovNze5zhGfHRMmqpTn2fGuJ3M33pdoCt4dje3Nupi8GT
7f7eWlXiEt5WbqesplPMXnkt5KdtI/dPjgFCuBKLVc8bN6fOMP5KxrJ/kjj4Bos2waYqVyC3mKe2llZgPYn4wCppr28kO1scCf43Ozr/VYVcDp78Qa5uc/or
Fe4gU7kl5DHY0TvjF2K43AaQgJpqq//iP8AMFS+t98ThfQxXwas+RPgfmSDMAiQfl1D2lUa6HVQrdgTcdYTfGt2P57tfKOHZAJfxk5rOXlMvqtOVH9jvsPdw
qp2R8zsG0+GbJNwzxZopNJXXEEZBIVuE+794diLj/A12+lHzCCnm266OxgpJZ81eJoRXBtvT0f5zcTQ8bXbenSQT5k9pM70D8L1Z8yA+D0z7l5c2e2AnvZ1H
15mhkvcUNkiqwUxz1qBLw+flI/0/ZAE1FCw5Bp2pBpPq5P0omOQNWTPg/UGTe5zy0V0TMunyZh/pFuoEphfl4aWCT+nKiUdjwOMLIvxl58Ld9DbyULxAe4yO
kGfK/fEUQOR6d4GwQDGz4Tc9PqC/Gy7oO7VuXKZ7N3lYDndVhjsj+GOwIHhDuv8OsOxFmDjao+4idsFvNqGV0/ap88KdQImuuocpMh3L+5OZbpSx3uoL+Lx5
pH+KTJdqQP7WIWBUqpI7iJJyM+ckwgr8dcJk99g1GbipklyYx1pukT76Hvshp5jllfoD6Ld+1H8S9CLIdqZpf/j2Y2+ojuoaY88Yuxq+H61j7qVa4fzl1GZ8
WWKy+7b5KltXrI5mKM/BYv0i9/eO+jpMQ4OPXtMrocWoSv5B1Dr8mh5+P7KW+SHfCzLFRr6OZNOcWOWtZxKbHUzXqsgw/+AYH+FvZKv5Oey20roySgZRgezs
L5sLNZ4evpeaUOgy1Ybzm1SV6iZk6Zs8zTijLoRa+HaB/Cs6gn8ndwaQfARfIQVIE7XL/9zTlHoO6w9VHiYdxiHSOhrqF8hBOqJXV+qRXs0QaCnlwG+F6P33
P9xZ+OmusSu+hOLIGcJv7opUrTB/8d6CyfhaWGWcfKmgilxFfqNURhco+/OnSeH7i02R+g/pzZYB+1cX11On8PPoes99bAX2M+ivbGGbVZ0sZ+CvtuvdPNdR
Tj9t6GXORM/kGWQVGOd7+v/vDxjYSRu1MRm7Jc9iT0HZ9+SIcEfX9zN6xm2E+NdSqmYcltRKzRLkmnbsknGXtBfwM8AQ0X/3PB32OFdJYxaIrqTq6B36Nt0K
Yrvk/R4rknsByr+o19Q6nM62Vp/GpmHl2bdSb3hq8+j9yTbTTrDfbaUxgYj5Sh8pnjtLH4b8b6P5QoFdKgn9h5qCIi1jPuOewqbFFGqb5Ss2F+IfHon/Dqen
EvBPDbEHO0qtIr/O/pvtjY0Iz8dhPU0PhNmQmxK0F3V7ctNOel4JdaTy7h1UD4gda5Ii/m+zXYI1+hWetTn112pfcrSY5l4HXpuTchUlnXD/h+T6h6pn6bFK
KOFkTDfKSv1NboPn/x59f8S6AQVrrPB0Vsp6BY+keKmZOQtAP6vR24J9+S34DKYYsy4n0NLRwjbmJrZaEkol8uGKN4K/B6Y5UOPG4JJeLvV0cmnxT19pTw2I
jS/513LjvBLQW2om7qFL8OO0DYH9xO/CUw5XlwN/NI7KG7yt4f275vxdaQZ+MrmOPl95l/UD6G++D1OXSyu4MFM3w1vTP8r9AhtpKQ1J/04FfnXkRvl3vH6g
LrCBOiJ+Jn7BfVndIlfCITdAktFG8k1lY5jbhIWEm+mv/6u0YBme5FZqveH8H6LzC2eE1vDTEf1XNSezcdoJqUHqV6wbaE02zDbNUJ+AfD5qMf28+WHcY5eb
/lN7CZM8veD5raP3B8/5NyC/Wmlqvmz5SC03rswc7DIB/joIVMwG1Qf6u0tPZi/xFF3c0Jm5rh4zLdEHrwt/40FE/6nyPcDPR76B57CzA5XmmcW/ddUG/9kl
9zN0EBNg/UDKfGY62do3TBjEDvAtpR74v0LvJ8sSWb+y+h7W1/nK6KeCPfS/7mcWBDeBfIoyFT+TPA7099Y51FSK+l3+LWEIN57vRH/VewA/s9H+Y2c53G1t
zAflG+gzuiU/hTqbMxn8v4R6mJiNHgl/0wFfM2UX9ov2Eq/CdqIH8xN1De7/XkXnp0Z44R0dx2CxoZJL5lD1zf2IjeZJsP49Mc1yHc2BZ5/0MYSY6pda0l25
99aV7sf6JuDOdtaIfJa8DPi3vdoGfUR7iTFoq4K1WEOIehfEw0QfE9zUOKZoBktjy2blk/AbO465rZr0ecCdV6L93+fQ84AcXX1AtrAsSVyAbc2aSFzxhu1S
BRvlWwmzGcX01XxxvOqW6koWWon7JK2UVYi9xYwR+y9RpLyw/Zx0pvmedNh3B7fH94f4utL0k3umEgOe9newpSZZB1E7PB3x0rYj9ADzV1h7QPT9j6AM2aSj
qVKdeWWCF8D1ktQpqgnEtq3oZnGlfBHi/2/an+IB8oLcwNsGzScrGEdQOvhn2ej7P43w04D2m+IV4zLFqrm1c9g94jr05q5YCPdYsTb41iL1kDSHaaaurr7R
MidmumDlYsHizaPvLzbDWoK22haM8j1QC9WSqptcU4gBtyUaEwrSnPmA5K66Jk+jZ6q/G26mxBKH0Ul4NeCvm5H6BVmdWxzQ3N6rSXIhxpdWkohzhT+CfX+1
NBT2Lj3PhnujZY2zNyZ5Q9lG0yh6pkFLCtc+hkj/1XHYtRq8+TjWX84jphkvCOOF1c5iwE1PhBjlyuZSEP8muILsTPWMkqD70ZUyTRaXy8LerxVG8Y+RgITe
iRd4Jx1rPi8zulVZDfezO8Wn6kjvF+CPU9qBNJ3U9TT/XKaDeaFtqToO9l8l8v0hyNtAGfB/nh/mz6eHYoT/b9cXvizYv5/rGNQfywHlf3l+2VCVbEhelL9Q
NqyV7YvaKTy/EX3/eLF/GXQLi+QEeSm30jdK3KOel59DbnQPQ5TF4U6No5lv6Fobfh7P921g7pO30U3aSkD1gvjI+dv5MyD+/indUhuxDTBGLzCxsh08WrZc
4F8qE+H8NuYwdtezjmioHKIbKCPwsloA8DcrWr+ElNnwUznfLup8dh3mG9614gDDAPC/r5IaO1JiuPC7dS5LX3Nv8jDFspWFsmyufyd0ZbzR+8/V/koQSRaL
It2EekmfpYfhd1w1Qf6LnGsoYQm/W3yBQujjln6k31eJivFOpncGJgH33o3y13BP+G0j0v0UK0teJU0MamgnPwL7jBZPkyhaDT6bZHJwhMjy3zM9uVNoKyk+
8AG8IjFa/xeJR+BJveSb5H3MT1IMaXqY/AT4L01eTwXRLPisLHqKfIMW5xsSc7lT3CB9d+DcZtAYF8H/LO0TZGL71EnYY+hMZdC9lAN8MnBzV+E51dg0H3TT
W/wefWkcIe0w7mEN3FU1V18DT/0v2r/55l0AmhijPkHH0GNrlvPg3vaV28H7WzOMY83tPGfAyi38TZRipCzMJcrTfewjBcKbDKjoH60/bksonHa/ckW8Rg0V
0+RY74ycj8ANu8nifFXxBTBtzeAN4SA3Xz9oSaF72UerEvkRUPEpmv8eVZKhRkiQmpWHt82UyYHx1EfCbgy/kXlNWiJ+Am6bqMXh5+mA9lFOwfumVZYRuj3s
/3k0/qWmhd8EfyBcSb3la6YOUqublJxvsP8p5kViZfEsvGmdqHeW0pi26nG8erYNc5vyrN0Bv85o/TLfXRzOyLkeahk8DxHvKXFXbgq+MTclU67t3AyePFg7
oyxn72glDNONZ8mfqnbF8gF7vaP3jytF5xZ4R5pvrmTnE8Iz2Uxh7tKA/23mod7+i51EuDe5YvMT5xJXozIuD0G3Mg+sCW+lOCZE708WJE6pDv1/3MB/j+E5
F4Uv3h5bDoe7jnlXRcuGJcAfpeRb+FuhhpzjPG+ch32o3cZbBrijWnT+f7vlDNR/tbFk+TF11GSQHis3xA9QH7XkNyglczJB0/3MU4nDolnL185iJfQhaE++
FlglPzXaP3SbgT98OQ1VE13FXE69qDRSZoPWLxTmC588OqDkvMviPYVNkdf4y2DftBhrJ2E9RJVK0fuTUdpf8P09AU8ZuNeUzT79XVZNUYbztbQMEJKFcKe3
nGmn5wbVADdzIaoJ24ezFu4FxIY7K//7/oDA4nAmLCxXylOj0fImG15cfwvYWJnC+L7K62Bv//oew/c4lC64Tt9nZsR9pXqlzQf+vxLt/3XyY4DG17676vqs
Z5QhxkmdFNoBIpziFPNR2QD84Uz5xZnK1pe70BlcMdnAbFOKoOI/E50fVv2Af+Q6P0x4573KrsHOkyPk8lB/z1YmEcYUA+xtAs0xNagdclfqJVtEjfFMDIDt
kBNMZP9uvX34Nkkcnt++oBl7jd5IHhNKQ2wbI3dlK5Aq+NZE6gX1ozdHG0lmsUGIn6VCY2B/zaP9/4ee0SC/UL5HKr6q1Gh2ZVYx6RpEtPviA7Yeng+R4LNT
oU/TaUlNLBuZPGuWdsHfDfzjWrR/MP9/PeLFakHBW/qy+QRWNqHMpjrQUdyP9jfeMd+FN/0/qOvxpUpdKt5SFr1my/YVCeHZ22pR+WWpBBt+m+pizcdcY88u
YaGcQm2H3mBv6p3yJjEeVqqlVMtf4hZ9vwjJ1Hf28fqv+O/g+xOj8xcx9DroUdzznk/tQw1Qxupv1ZOFYFukgAyKP/GpEInP+IcrIlNRn7fFQ1azArEzVUB3
baPzl5783eHbCuk36Tn5RpnvX5o5MLMY4DeOHCLPFrcAN5T2f5B6sZu0SvQ4guY86kC2Mxn2u0j+dSDpkz9cY/bRMpwrlNfqfSxFbAz+u85cXa4sbQnnpv6R
SiJ3KBBDDqAus9m+zuw5PDwVGJHP9vwIf62Ks/VJqk3IUh9RJYQYOdwX7Ssm5/vB//9SnUo+O00vkWIyPCOG1TyBLsLDUxkR/OHS2hUw/+TrqJQvfMOflSdT
S1w7jOG8nvJWKNUCviVomdDU/NHd1NUqjnSn0UrCWj4Ia2dH5veQh+av8E0En9D0/F+2HC+cxq908gkBQE3vtPtCk+Vwf4AMT2ti3OeL5ddmpvpe4kOTY4zh
3ONr9P7lNbEA8q8u8K0W/Y01xUZiaWFrZnh+6GVqgTg1Zwl46S6yHTlUWMz3dW8xdRRr1L7mHg7+ZYue/y0Wgkq4dN5e858oKdmFteqxrFWQH95c8Zd7jLMx
WGq69yg52XdT+aR8IFP0B4Zt4fd/EDkpIj/VaAL8DBK88meSN/TUcXFx3h042/c5rHzXWx3km0sL3Yepv1MGkAeomUwXdLevQTh33xzRX0i7Dt4cdI/TypEp
rkbqD8Zywk3I7W7nvpA2SFfg2dnCiTSCmJ5EST/jCbUs7JpU+H4qZFVKxH9eaKMgEmYUlJYXpY3GBHkqdcNYBvx3Qk57cYISnkSJzSztHsFsJGSiLOPk/rHc
8tphfWekfkc6+P3Qra0om9R+3nb0USKGHQvvqUFG7LnjLCmjIH+EHs60IR1iyBlDY8Zjxuf6RcgYfNH5kRPKC2D7MmoM2VPtQ44lJ+NLDNlgm1KiiI40tQdP
3gIzlYX0cqU21Y1bwF6UTwVrQnxfFeXv03xd+Js1iorehPuGM4SOo2gX0P9u7wDyOHkK3jLrTS7AzjFPtIZ4Ne6F7Xrwuv8IZKzx0fufKvxH+GmQOEfNVpYn
oMSaiinodvisX1Zbeq25rik8yf6dOTNxuJBI12a22d8G2iSUBvzvjfCv45IxFTzppjzDNQTvLz1Wn0pF+OAa4W8kG+Id6F0I2LgvVyZ/VuooqstC9WK6+7fQ
7eH5SdHv7ypjK4eFp+37kxvMDxXEP0V/Bt9FB/dzzl+UPPFLLYgUgbkbtpJj1Vf4z+QETld6Ev1Aq6ej+WcqVhrY8CflspqNxqt/6I8z53jTQDeqQdPKS+FO
8it1p+EB1dTfAo+lh9Kp/JdaJuhqzhWj779lXQWOqKbsVGeI38mE0ss00bMLPuvjS5NHiBtgb/WVboa1ZF3/FvNv1EbcULDP6IJTlYjeP35xJ8L/9ZdfqL/I
T/jJPsj480qH52vE0tLl7Csw5bPMLXtvkN+krdmenFRiTU3GYwb/muaNrN9dbgzfH7aO76FMR097N2ZPwZicyjDf8wM6P7+b/UndhNwUfTyjyz8HSynV3e3T
/2L+5iro3xeauevrjM6jSlPuM11JX5s+NqDRSYXlAj7CwH6nTnff0fvT3XObNais5vgnSguCCwv/5F+rG73l6pUPYg1+hjmbHf6qO/Myhu1oGv0mgAifR3YF
J+IStyYWTNi2uujPHQvss+y16lmKQrZS7E/1AtynrXnbnyjv5RkZxvT8oomhbv46mndr53r97aNCm4JTt33d9SVULahY69etu/0X4Su7Nm5vvXH1MgLNTTl8
srgg9EO9Ijlx+98Ynj5s6/S6MJPu/8GexRbb+oPp0PaS1gH1J9lO20op34Ua1SsZIvaIwWtFJwIbNlWq/1kZ5/9x17J6PzIt7cv/bxY8mzh3ym/VM3xruHDz
C8t3Ox5v8dpkuIN/Rf2WK6bfzC9qtGxdrtBvBvUVwmdAaGaxdMsh3Y4d0WbPtk5f82nzi9X/TeC+h4cAlESIIjADkjwQa1qcN9fd8HjhKYvzG19vn6zNZdCw
6c28SPML+tGm3ZtSzXj3Ljd4aHZ8K4r5UFt0DKcZPdyQt23vph2bNddyWD9fzrORYXvYJqkNDy1MzHl39W+M2/LOnHPrwh3Jpg7W17ZoGm3eemsDk86FHUXm
qpZvF1ca1G3uXtq4IXxL8fpHm0vMN1hM1qndwb7q8fojuxONq9dnm0w3NTdM0ji+87CB7u4gy7N6DRu+bPhpprvlk8WHLRqWFw2CLVi2BW1cs/nxRpHdZYbX
VhbuVjTsVXI1qt/Aapi5kwEVgH2vsiNdx2Fr3451JuuN443Mtk4z1NXkM43d+GbzB60vGwKMXEx716wxebzjp/I2HV0T5uXOGnYGC4yaNxmorV0PAMYPXXE=
"""

if __name__ == '__main__':
    main()
