"""
Kart-Datenbank: Welche Leihkarts und welche Fahrer sind schneller?
==================================================================
Sammelt alle Rennen, trennt rechnerisch den Einfluss von FAHRER und KART und
schreibt das Ergebnis nach "Kart-Datenbank.xlsx" (Karts ohne Fahrereinfluss,
Fahrer ohne Karteinfluss) sowie in zwei Grafiken.
Benötigt kart_gemeinsam.py im selben Ordner.

BENUTZUNG
  1. Neue Rennen mit scan_import.py einlesen (landen im Ordner "Rundenzeiten").
  2. Dieses Skript starten.
  3. Einmal "Fahrernamen.xlsx" durchsehen und danach noch einmal starten.

WARUM DIE FAHRERNAMEN SO WICHTIG SIND
  In einem einzelnen Rennen lassen sich Fahrer und Kart nicht trennen: Niemand
  weiß, ob Lieven schnell war oder sein Kart. Erst wenn derselbe Mensch mehrmals
  in verschiedenen Karts sitzt, wird der Unterschied sichtbar. Dafür muss das
  Skript wissen, wer derselbe Mensch ist. Zwei verschiedene "Max" oder "Benni"
  und "Benny" für dieselbe Person verfälschen das Ergebnis.
  -> In "Fahrernamen.xlsx" nur die gelbe Spalte "Person" anpassen. Die Einträge
     bleiben bei jedem weiteren Lauf erhalten.

KARTWECHSEL IM RENNEN
  Eines der beiden Karts steht im Ausdruck ohne Namen ("Kart 62"). Das Skript ordnet es
  über die Uhrzeit dem Fahrer zu, der kurz vorher aus- oder kurz danach eingestiegen ist.
  Gewechselt wird meist, weil ein Kart defekt oder auffällig langsam ist. Das abgestellte Kart
  zählt deshalb nicht fürs Tempo (VOR_WECHSEL_WERTEN), es wird aber gezählt, wie oft ein Kart
  im Rennen abgestellt wurde. Mit VOR_WECHSEL_WERTEN = True zählen beide. Das wäre der beste
  Kartvergleich überhaupt: gleicher Fahrer, gleicher Tag, zwei Karts.

SO WIRD GERECHNET
  Tempo eines Einsatzes = Rennen + Fahrer + Kart + Zufall
  - Tempo: Median des Abstands zum Feld zur gleichen Uhrzeit (Sekunden je Runde).
  - Fahrer und Karts werden als Abweichungen vom Durchschnitt geschätzt und umso
    stärker Richtung 0 gezogen, je weniger Einsätze es gibt (gemischtes Modell).
    Ein Kart mit einem einzigen schnellen Rennen wird so nicht gleich Spitzenreiter.
  - Im Winter wird an den Karts geschraubt. Mit jedem Winter, der dazwischen liegt, sagt
    ein altes Rennen deshalb weniger über das heutige Kart (WINTER). Bei den Fahrern
    zählen alle Rennen gleich, ihr Tempo ist über die Jahre sehr konstant.
"""

import difflib
import math
import re
import warnings
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from kart_gemeinsam import erstes_kart, feld_median, finde_kartwechsel, lade_rennen

# Auf Macs mit M4-Chip meldet NumPy bei Matrixrechnungen Warnungen wie "divide by zero
# encountered in matmul", obwohl die Ergebnisse stimmen (bekannter Fehler in Apples
# Rechenbibliothek Accelerate). Nur diese eine Meldung wird ausgeblendet.
warnings.filterwarnings('ignore', message='.*encountered in matmul', category=RuntimeWarning)

# =============================================================================
# KONFIGURATION
# =============================================================================

# Projektordner: der Ordner über "skripte". Wird automatisch gefunden.
BASIS_PFAD = Path(__file__).resolve().parent.parent

# Alle Excel-Dateien in diesem Ordner werden verwendet (erstes Blatt).
RENNEN_ORDNER = 'Rundenzeiten'

# Zusätzliche Rennen aus anderen Dateien, normalerweise leer. Beispiel:
# WEITERE_RENNEN = {'2027-03': ('Andere Datei.xlsx', 'Blattname')}
# Bezeichnung mit Jahr und Monat beginnen.
WEITERE_RENNEN = {}

# Wie ähnlich ist ein Kart nach einem Winter noch sich selbst? 0.85 = zu 85 %, nach zwei
# Wintern 0.85 * 0.85 = 72 % und so weiter. Innerhalb einer Saison zählt alles voll.
# 1 = Karts ändern sich nie, 0 = jede Saison beginnt bei null.
# Geschätzt aus 24 Rennen von 2020 bis 2026 (bester Wert 0,84, plausibel etwa 0,6 bis 0,95).
WINTER = 0.85

# Nur Rennen ab diesem Zeitpunkt, z.B. '2027-01', wenn es ganz neue Karts gibt.
# None = alle Rennen. Für normale Änderungen im Winter reicht WINTER.
NUR_AB = None

CUTOFF_SECONDS = 80     # wie in 55Runden.py: langsamere Runden = Boxenstopp
MIN_RUNDEN = 10         # kürzere Einsätze werden nicht gewertet
MIN_KARTS_FELD = 5      # so viele Karts müssen für den Feldmedian fahren

# Verschiedene Schreibweisen derselben Person: 'Schreibweise': 'richtiger Name'.
# Gilt für alle Rennen, auch für künftige.
GLEICHE_PERSON = {
    'Benni': 'Benny',
}

# Zwei Fahrer mit gleichem Vornamen im selben Rennen: 'Vorname': 'Name des Langsameren'.
# Fährt nur einer mit, lässt sich das nicht automatisch entscheiden -> Fahrernamen.xlsx.
GLEICHNAMIGE = {
    'Frank': 'Frank S.',      # keine Nachnamen: Diese Datei ist öffentlich
}

# Wer mit wem fährt: 'Name auf dem Ausdruck': ('fährt auch mit', 'dann ist es').
# Steht ein "Christian" im selben Rennen wie Björn, ist es Christian P. Fährt Björn nicht
# mit, bleibt es offen, wer es ist. Ein anderer Eintrag in Fahrernamen.xlsx hat Vorrang.
FAEHRT_MIT = {
    'Christian': ('Björn', 'Christian P.'),
}

# Regenrunden zählen nicht mit: Im Nassen entscheidet das Können viel stärker als
# das Kart. 1.05 = Runden, in denen das Feld über 5 % langsamer war als im Trockenen.
# None = alle Runden werten.
REGEN_SCHWELLE = 1.05

# Einsätze bis zu einem Kartwechsel werten? Wurde wegen eines Defekts gewechselt,
# wirkt das alte Kart langsamer, als es normalerweise ist. False = weglassen.
VOR_WECHSEL_WERTEN = False

# Rückstände oberhalb dieses Werts werden gestaucht. Ob ein Anfänger 3 oder 5
# Sekunden verliert, liegt an ihm und nicht am Kart.
STAUCHUNG_AB = 1.0

DPI = 300
PLOT_ANZEIGEN = True

# =============================================================================
# ENDE KONFIGURATION
# =============================================================================

NAMEN_DATEI = BASIS_PFAD / 'Fahrernamen.xlsx'
ERGEBNIS_DATEI = BASIS_PFAD / 'Kart-Datenbank.xlsx'
GRAFIK_KARTS = BASIS_PFAD / 'Kart-Vergleich.png'
GRAFIK_FAHRER = BASIS_PFAD / 'Fahrer-Vergleich.png'

GELB = PatternFill('solid', fgColor='FFF2A8')
FARBEN = {'schnell': 'BBD8F9', 'eher schnell': 'E1EEFC', 'unklar': None,
          'eher langsam': 'FBE3E3', 'langsam': 'F4BABA'}


# -----------------------------------------------------------------------------
# 1. Alle Einsätze sammeln (ein Einsatz = ein Fahrer in einem Kart in einem Rennen)
# -----------------------------------------------------------------------------

def sammle_einsaetze() -> pd.DataFrame:
    quellen = {p.stem: (p, 0) for p in sorted((BASIS_PFAD / RENNEN_ORDNER).glob('*.xlsx'))
               if not p.name.startswith('~$')}
    for name, (datei, blatt) in WEITERE_RENNEN.items():
        quellen[name] = (BASIS_PFAD / datei, blatt)

    zeilen = []
    # Alle Rennen laden. Dasselbe Rennen zweimal eingelesen? Dann nur einmal zählen,
    # und zwar die Fassung mit den meisten Fahrernamen. Erkannt wird es an gleichen
    # Bestzeiten in gleichen Karts, auch wenn die Datei anders heißt.
    rennen_liste = []
    for rennen, (pfad, blatt) in sorted(quellen.items()):
        if NUR_AB and rennen < NUR_AB:
            continue
        r = lade_rennen(pfad, blatt)
        kennung = {(r.karts[f], round(r.zeiten[f].min(), 2)) for f in r.zeiten.columns}
        mit_namen = sum(not re.fullmatch(r'(Kart|Spalte)\W*\d*', f.strip()) for f in r.zeiten.columns)
        rennen_liste.append((rennen, r, kennung, mit_namen))
    for rennen, r, kennung, mit_namen in rennen_liste:
        gleich = [(n2, name) for name, _, k2, n2 in rennen_liste
                  if name != rennen and len(k2 & kennung) > len(kennung) / 2]
        # Bei gleich vielen Namen gewinnt der alphabetisch erste Dateiname
        besser = [name for n2, name in gleich if (-n2, name) < (-mit_namen, rennen)]
        if besser:
            print(f'  {rennen:<22} ÜBERSPRUNGEN: dasselbe Rennen wie {besser[0]}')
            continue
        zeiten = r.zeiten.where(r.zeiten < CUTOFF_SECONDS)
        feld = feld_median(r.zeiten, r.runde0, CUTOFF_SECONDS, MIN_KARTS_FELD)
        abstand = zeiten - feld
        zusatz = ''
        if REGEN_SCHWELLE:
            nass = feld > np.nanquantile(feld.values, 0.1) * REGEN_SCHWELLE
            abstand = abstand.mask(nass)
            anteil = nass.sum().sum() / feld.notna().sum().sum()
            if anteil > 0.05:
                zusatz = f', {anteil:.0%} der Runden wegen Regen nicht gewertet'
        wechsel = finde_kartwechsel(r)
        abgestellt = set()          # Zeilen mit dem Kart, das zuerst gefahren wurde
        for kart, name in wechsel.items():
            vorher = erstes_kart(r, kart, name)
            nachher = name if vorher == kart else kart
            abgestellt.add(vorher)
            zusatz += f', {name} wechselte von Kart {r.karts[vorher]} auf {r.karts[nachher]}'
        gewertet = 0
        for fahrer in r.zeiten.columns:
            werte = abstand[fahrer].dropna()
            zaehlt = len(werte) >= MIN_RUNDEN and (fahrer not in abgestellt or VOR_WECHSEL_WERTEN)
            # Abgestellte Karts bleiben in der Liste, auch wenn sie nicht gewertet werden
            if not r.karts[fahrer] or not (zaehlt or fahrer in abgestellt):
                continue
            zeilen.append({'Rennen': rennen, 'Name': fahrer, 'Kart': r.karts[fahrer],
                           'Wechsel': wechsel.get(fahrer, ''), 'Runden': len(werte), 'Beste': zeiten[fahrer].min(),
                           'Abstand': werte.median(), 'Gewertet': zaehlt,
                           'Abgestellt': fahrer in abgestellt})
            gewertet += zaehlt
        print(f'  {rennen:<22} {gewertet:2d} Einsätze{zusatz}')
    if not zeilen:
        raise SystemExit('Keine Einsätze gefunden: RENNEN_ORDNER und WEITERE_RENNEN prüfen.')
    return pd.DataFrame(zeilen)


# -----------------------------------------------------------------------------
# 2. Fahrernamen zu Personen zuordnen
# -----------------------------------------------------------------------------

def ordne_personen_zu(d: pd.DataFrame) -> pd.DataFrame:
    """Liest Fahrernamen.xlsx, ergänzt neue Einträge und gibt d mit 'Person' zurück."""
    alt = {}
    if NAMEN_DATEI.exists():
        bekannt = pd.read_excel(NAMEN_DATEI, dtype=str).fillna('')
        for _, z in bekannt.iterrows():
            if z['Person'].strip():
                p = z['Person'].strip()
                alt[z['Rennen'], z['Name'], z['Kart']] = GLEICHE_PERSON.get(p, p)

    d = d.copy()
    # Doppelte Namen in einem Rennen heißen "Frank.1" (Excel) oder "Frank (#66)" (Scan)
    d['Basis'] = d['Name'].str.strip().str.replace(r'\.\d+$| \(#\d+\)$', '', regex=True)
    d['Basis'] = d['Basis'].replace(GLEICHE_PERSON)
    person, hinweis = {}, {}
    for (rennen, basis), gruppe in d.groupby(['Rennen', 'Basis']):
        gruppe = gruppe.sort_values('Abstand')         # der Schnellste zuerst
        for i, z in enumerate(gruppe.itertuples()):
            if re.fullmatch(r'(Kart|Spalte)\W*\d*', basis):
                # Ohne echten Namen nie mit anderen Rennen verbinden
                person[z.Index] = f'{basis} ({rennen})'
            elif len(gruppe) == 1 or (i == 0 and basis in GLEICHNAMIGE):
                person[z.Index] = basis
            elif basis in GLEICHNAMIGE and i == len(gruppe) - 1:
                person[z.Index] = GLEICHNAMIGE[basis]
            else:
                person[z.Index] = f'{basis} ({rennen}, Kart {z.Kart})'
                hinweis[z.Index] = 'Name doppelt im Rennen: bitte zuordnen'
    schluessel = {i: (z.Rennen, z.Name, z.Kart) for i, z in zip(d.index, d.itertuples())}
    # Wer mit wem fährt: Dann ist aus dem Vornamen klar, welche Person es ist
    bekannte = {}
    for rennen, gruppe in d.groupby('Rennen'):
        namen = set(gruppe['Basis'])
        for i, basis in gruppe['Basis'].items():
            begleiter, richtig = FAEHRT_MIT.get(basis, (None, None))
            if begleiter in namen and richtig not in namen and person[i] == basis:
                person[i] = bekannte[i] = richtig
    # Deine Einträge aus der Datei haben Vorrang. Steht dort nur der Name vom Ausdruck,
    # hast du nichts geändert, und die Regel oben darf ihn ersetzen.
    person = {i: p if i in bekannte and alt.get(schluessel[i]) == d.at[i, 'Basis']
              else alt.get(schluessel[i], p) for i, p in person.items()}
    # Karts ohne Namen bekommen die Person des Fahrers, der umgestiegen ist
    for i, z in zip(d.index, d.itertuples()):
        if z.Wechsel:
            vorher = d.index[(d['Rennen'] == z.Rennen) & (d['Name'] == z.Wechsel)]
            hinweis[i] = f'Kartwechsel im Rennen: gefahren von {z.Wechsel}'
            if schluessel[i] not in alt:
                person[i] = person[vorher[0]] if len(vorher) else z.Wechsel
    d['Person'] = pd.Series(person)

    # Hinweise, wo sich ein prüfender Blick lohnt
    # (abgestellte Karts zählen dabei nicht, sonst sähe jeder Defekt nach zwei Personen aus)
    gewertet = d[d['Gewertet']]
    spanne = gewertet.groupby('Person')['Abstand'].agg(lambda s: s.max() - s.min())
    personen = sorted(p for p in gewertet['Person'].unique() if '(' not in p)
    je_person = {}
    for p in personen:
        teile = []
        if spanne[p] > 2:
            teile.append(f'Tempo schwankt um {spanne[p]:.1f} s: wirklich dieselbe Person?')
        aehnlich = [q for q in difflib.get_close_matches(p, personen, 4, 0.75) if q != p]
        aehnlich += [q for q in personen if q != p and q not in aehnlich
                     and (q.startswith(p + ' ') or p.startswith(q + ' '))]
        if aehnlich:
            teile.append('ähnlich: ' + ', '.join(aehnlich))
        je_person[p] = ' | '.join(teile)

    # Einträge anderer Rennen (z.B. wegen NUR_AB ausgeblendet) nicht verlieren
    zeilen = {}
    for i, z in zip(d.index, d.itertuples()):
        h = ' | '.join(t for t in (hinweis.get(i), je_person.get(z.Person)) if t)
        zeilen[schluessel[i]] = (z.Person, z.Abstand, h)
    for k, p in alt.items():
        zeilen.setdefault(k, (p, None, ''))

    mappe = Workbook()
    ws = mappe.active
    ws.title = 'Fahrernamen'
    ws.append(['Name', 'Rennen', 'Kart', 'Abstand zum Feld (s)', 'Person', 'Hinweis'])
    for (rennen, name, kart), (p, abstand, h) in sorted(zeilen.items(),
                                                        key=lambda x: (x[0][1].lower(), x[0][0])):
        ws.append([name, rennen, kart, abstand, p, h])
        ws.cell(ws.max_row, 5).fill = GELB
        ws.cell(ws.max_row, 4).number_format = '+0.00;-0.00;0.00'
    formatiere(ws, [22, 22, 8, 20, 28, 70])
    mappe.save(NAMEN_DATEI)
    return d


# -----------------------------------------------------------------------------
# 3. Fahrer und Kart trennen
# -----------------------------------------------------------------------------

def stauche(abstand):
    """Große Rückstände abflachen, alles unter STAUCHUNG_AB bleibt gleich."""
    zuviel = np.clip(abstand - STAUCHUNG_AB, 0, None)
    return np.minimum(abstand, STAUCHUNG_AB) + np.log1p(zuviel)


def _zuordnung(spalte):
    """Tabelle aus 0 und 1: Welche Zeile gehört zu welchem Fahrer/Kart/Rennen?"""
    namen = sorted(spalte.unique())
    return np.array([[float(w == n) for n in namen] for w in spalte]), namen


def saison(rennen):
    """Das Jahr aus der Bezeichnung des Rennens: '2024-08-17 Lauf 22' -> 2024"""
    jahr = re.search(r'20\d{2}', rennen)
    if not jahr:
        raise SystemExit(f'Im Namen des Rennens "{rennen}" fehlt das Jahr. Bitte die Datei umbenennen, '
                         'zum Beispiel in "2026-08-23 Lauf 18.xlsx".')
    return int(jahr[0])


class Modell:
    """
    Gemischtes lineares Modell. Wie stark Fahrer und Karts typischerweise streuen,
    wird aus den Daten bestimmt (REML: alle Kombinationen eines Gitters probieren
    und die wahrscheinlichste nehmen).

    Ergebnis: fahrer         Tempo jeder Person (alle Rennen zählen gleich)
              kart           Tempo jedes Karts in der neuesten Saison
              kart_damals    Karteinfluss je Einsatz, so wie das Kart in dem Jahr war
    """

    def __init__(self, d: pd.DataFrame, mit_kart=True):
        self.y = stauche(d['Abstand'].values.astype(float))
        self.X, _ = _zuordnung(d['Rennen'])
        self.Zf, self.personen = _zuordnung(d['Person'])
        self.Zk, self.karts = _zuordnung(d['Kart'])
        # Wie ähnlich sind sich zwei Einsätze im selben Kart? Je Winter dazwischen Faktor WINTER
        jahre = np.array([saison(r) for r in d['Rennen']])
        self.saison = int(jahre.max())
        winter = float(WINTER) ** np.abs(jahre[:, None] - jahre[None, :])
        gitter = np.concatenate([[0], np.geomspace(0.1, 8, 24)])
        ff, kk = self.Zf @ self.Zf.T, self.Zk @ self.Zk.T * winter
        n, freiheit = len(self.y), len(self.y) - self.X.shape[1]
        self.guete = -np.inf
        for f in gitter:
            for k in (gitter if mit_kart else [0]):
                L = np.linalg.cholesky(np.eye(n) + f ** 2 * ff + k ** 2 * kk)
                Xl, yl = np.linalg.solve(L, self.X), np.linalg.solve(L, self.y)
                A = Xl.T @ Xl
                rest = yl - Xl @ np.linalg.solve(A, Xl.T @ yl)
                s2 = rest @ rest / freiheit
                guete = -(np.log(np.diag(L)).sum() + 0.5 * np.linalg.slogdet(A)[1]
                          + 0.5 * freiheit * np.log(s2))
                if guete > self.guete:
                    self.guete, bestes = guete, (f, k, s2)
        if not np.isfinite(self.guete):     # echte Rechenfehler nicht verschweigen
            raise FloatingPointError('Modellrechnung lieferte ungültige Werte')
        f, k, s2 = bestes
        self.streuung_rest = math.sqrt(s2)
        self.streuung_fahrer, self.streuung_kart = f * self.streuung_rest, k * self.streuung_rest

        V = s2 * (np.eye(n) + f ** 2 * ff + k ** 2 * kk)
        Vi = np.linalg.inv(V)
        P = Vi - Vi @ self.X @ np.linalg.inv(self.X.T @ Vi @ self.X) @ self.X.T @ Vi
        self.fahrer = self._effekte(self.Zf, self.personen, self.streuung_fahrer, P)
        heute = self.Zk * (float(WINTER) ** (self.saison - jahre))[:, None]
        self.kart = self._effekte(heute, self.karts, self.streuung_kart, P)
        self.kart_damals = self._effekte(kk, d.index, self.streuung_kart, P)['Effekt']

    def _effekte(self, Z, namen, streuung, P):
        """Z: Wie viel sagt jeder Einsatz (Zeile) über jeden Fahrer oder jedes Kart (Spalte)?"""
        v = streuung ** 2
        effekt = v * Z.T @ P @ self.y
        unsicher = np.sqrt(np.clip(v - v ** 2 * np.einsum('ij,ik,kj->j', Z, P, Z), 0, None))
        return pd.DataFrame({'Effekt': effekt, 'Unsicher': unsicher}, index=namen)


def einschaetzung(effekt, unsicher):
    """Wahrscheinlichkeit 'schneller als der Durchschnitt' und Kurzurteil."""
    if unsicher <= 0:
        return 0.5, 'unklar'
    p = 0.5 * (1 + math.erf(-effekt / unsicher / math.sqrt(2)))
    if p >= 0.98:
        return p, 'schnell'
    if p >= 0.84:
        return p, 'eher schnell'
    if p <= 0.02:
        return p, 'langsam'
    if p <= 0.16:
        return p, 'eher langsam'
    return p, 'unklar'


def mit_urteil(effekte):
    """Sortiert nach Tempo und ergänzt Wahrscheinlichkeit und Kurzurteil."""
    t = effekte.sort_values('Effekt')
    urteile = [einschaetzung(z.Effekt, z.Unsicher) for z in t.itertuples()]
    return t.assign(p=[u[0] for u in urteile], Urteil=[u[1] for u in urteile])


# -----------------------------------------------------------------------------
# 4. Ausgabe
# -----------------------------------------------------------------------------

def formatiere(ws, breiten):
    for zeile in ws.iter_rows():
        for z in zeile:
            z.font = Font(name='Arial', bold=z.row == 1)
            z.alignment = Alignment(vertical='top', wrap_text=z.row == 1)
    for i, b in enumerate(breiten, start=1):
        ws.column_dimensions[get_column_letter(i)].width = b
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions


def schreibe_datenbank(d, abgestellt, m: Modell, tabelle, fahrer, erkennbar):
    mappe = Workbook()
    ws = mappe.active
    ws.title = 'Karts'
    ws.append(['Kart', 'Einschätzung', 'Sekunden je Runde gegenüber Durchschnittskart',
               'Unsicherheit ±', 'Wahrscheinlich schneller als Durchschnitt', 'Einsätze',
               f'davon {m.saison}', 'Personen', 'Zuletzt', 'Im Rennen abgestellt', 'Gefahren von'])
    for kart, z in tabelle.iterrows():
        e = d[d['Kart'] == kart].sort_values('Rennen')
        ws.append([int(kart), z['Urteil'], round(z['Effekt'], 3), round(z['Unsicher'], 3),
                   round(z['p'], 3), len(e), sum(saison(r) == m.saison for r in e['Rennen']),
                   e['Person'].nunique(), e['Rennen'].iloc[-1],
                   int((abgestellt == kart).sum()) or None,
                   ', '.join(f'{a} ({b[:7]})' if '(' not in a else a
                             for a, b in zip(e['Person'], e['Rennen']))])
        n = ws.max_row
        ws.cell(n, 3).number_format = '+0.00;-0.00;0.00'
        ws.cell(n, 4).number_format = '0.00'
        ws.cell(n, 5).number_format = '0%'
        if FARBEN[z['Urteil']]:
            ws.cell(n, 2).fill = PatternFill('solid', fgColor=FARBEN[z['Urteil']])
    formatiere(ws, [8, 15, 20, 14, 20, 10, 10, 10, 20, 12, 110])

    d = d.copy()
    d['OhneKart'] = d['Abstand'] - m.kart_damals
    d['Platz'] = d.groupby('Rennen')['Abstand'].rank(method='first').astype(int)
    d['PlatzOhneKart'] = d.groupby('Rennen')['OhneKart'].rank(method='first').astype(int)

    we = mappe.create_sheet('Einsätze')
    we.append(['Rennen', 'Kart', 'Person', 'Name im Rennen', 'Runden', 'Beste Runde',
               'Abstand zum Feld', 'davon Kart (geschätzt)', 'Abstand ohne Karteinfluss',
               'Platz nach Tempo', 'Platz ohne Karteinfluss', 'Plätze durch das Kart'])
    for z in d.sort_values(['Rennen', 'Abstand']).itertuples():
        k = m.kart_damals[z.Index]
        we.append([z.Rennen, int(z.Kart), z.Person, z.Name, z.Runden, round(z.Beste, 3),
                   round(z.Abstand, 3), round(k, 3), round(z.OhneKart, 3),
                   z.Platz, z.PlatzOhneKart, z.PlatzOhneKart - z.Platz])
        for s in (7, 8, 9):
            we.cell(we.max_row, s).number_format = '+0.00;-0.00;0.00'
        we.cell(we.max_row, 6).number_format = '0.000'
        we.cell(we.max_row, 12).number_format = '+0;-0;0'
    formatiere(we, [22, 8, 26, 22, 9, 13, 13, 15, 16, 12, 16, 14])

    wf = mappe.create_sheet('Fahrer', 1)
    wf.append(['Platz', 'Person', 'Einschätzung', 'Sekunden je Runde gegenüber Durchschnittsfahrer',
               'Unsicherheit ±', 'Wahrscheinlich schneller als Durchschnitt', 'Einsätze',
               'Abstand zum Feld, Mittel', 'Abstand ohne Karteinfluss, Mittel', 'Karts'])
    for platz, (person, z) in enumerate(fahrer.iterrows(), start=1):
        e = d[d['Person'] == person].sort_values('Rennen')
        wf.append([platz, person, z['Urteil'], round(z['Effekt'], 3), round(z['Unsicher'], 3),
                   round(z['p'], 3), len(e), round(e['Abstand'].mean(), 3),
                   round(e['OhneKart'].mean(), 3), ', '.join(e['Kart'])])
        n = wf.max_row
        for spalte, format_ in ((4, '+0.00;-0.00;0.00'), (5, '0.00'), (6, '0%'),
                                (8, '+0.00;-0.00;0.00'), (9, '+0.00;-0.00;0.00')):
            wf.cell(n, spalte).number_format = format_
        if FARBEN[z['Urteil']]:
            wf.cell(n, 3).fill = PatternFill('solid', fgColor=FARBEN[z['Urteil']])
    formatiere(wf, [8, 32, 15, 22, 14, 20, 10, 14, 18, 40])

    wx = mappe.create_sheet('Erklärung')
    for text in [
        'So liest du die Datenbank',
        'Minus = schneller. -0,50 heißt: Mit diesem Kart wäre derselbe Fahrer etwa eine halbe '
        'Sekunde je Runde schneller als mit einem durchschnittlichen Kart.',
        f'Blatt Karts: Stand der Saison {m.saison}. Weil im Winter an den Karts geschraubt wird, sagen '
        f'ältere Rennen weniger aus: Je Winter dazwischen bleibt ein Kart zu {WINTER:.0%} das alte '
        '(WINTER). Wurde ein Kart lange nicht gefahren, ist die Unsicherheit deshalb größer.',
        'Blatt Fahrer: dasselbe umgekehrt, also das Tempo des Fahrers in einem durchschnittlichen '
        'Kart. Rückstände über 1 s sind gestaucht; ungestaucht stehen sie in der Spalte '
        '"Abstand ohne Karteinfluss".',
        'Blatt Einsätze: "Plätze durch das Kart" +2 heißt, dass das Kart geschätzt zwei Plätze '
        'im Tempo-Ranking gebracht hat, -2 hat zwei gekostet. Gerechnet wird mit dem Kart, wie es '
        'in dem Jahr war, nicht mit dem Stand von heute.',
        'Unsicherheit ±: Der wahre Wert liegt in rund zwei Dritteln der Fälle innerhalb '
        'dieser Spanne.',
        'schnell / langsam: mindestens 98 % sicher. eher schnell / eher langsam: mindestens '
        '84 %. Alles andere ist unklar.',
        f'Rechnerischer Karteinfluss insgesamt: {"erkennbar" if erkennbar else "NICHT erkennbar"}. '
        f'Typischer Unterschied zwischen Karts: ±{m.streuung_kart:.2f} s je Runde, zwischen '
        f'Fahrern: ±{m.streuung_fahrer:.2f} s, Tagesform und Zufall: ±{m.streuung_rest:.2f} s.',
        'Regenrunden zählen nicht mit (REGEN_SCHWELLE).',
        '"Im Rennen abgestellt": So oft ist jemand mitten im Rennen aus diesem Kart in ein anderes '
        'umgestiegen. ' + ('Diese Einsätze zählen für das Tempo mit.' if VOR_WECHSEL_WERTEN else
                           'Diese Einsätze zählen für das Tempo nicht mit, weil das Kart vermutlich '
                           'defekt war (VOR_WECHSEL_WERTEN).'),
        'Nicht enthalten: Fahrergewicht, Verkehr, Defekte und Änderungen des Betreibers am Kart. '
        'Ein großer Umbau im Winter wird erst durch neue Rennen sichtbar.',
        'Bekommen Stammfahrer regelmäßig bevorzugte Karts, lässt sich das nur teilweise trennen.',
        f'Rennen: {", ".join(sorted(d["Rennen"].unique()))}',
    ]:
        wx.append([text])
        wx.cell(wx.max_row, 1).font = Font(name='Arial', bold=wx.max_row == 1)
        wx.cell(wx.max_row, 1).alignment = Alignment(wrap_text=True, vertical='top')
    wx.column_dimensions['A'].width = 110
    mappe.save(ERGEBNIS_DATEI)


def zeichne(tabelle, einsaetze, datei, titel, ohne, vergleich, vorsatz=''):
    """Schätzwert je Kart oder Fahrer mit 90-%-Bereich, der Schnellste oben."""
    farbe = {'schnell': '#257de0', 'eher schnell': '#84b9f3', 'unklar': '#b0b0b0',
             'eher langsam': '#ec9a9a', 'langsam': '#dc3c3d'}
    fig, ax = plt.subplots(figsize=(11, 0.32 * len(tabelle) + 2))
    y = np.arange(len(tabelle))
    ax.axvline(0, color='#666666', linewidth=1.2, zorder=1)
    for i, (kart, z) in zip(y, tabelle.iterrows()):
        f = farbe[z['Urteil']]
        ax.plot([z['Effekt'] - 1.645 * z['Unsicher'], z['Effekt'] + 1.645 * z['Unsicher']],
                [i, i], color=f, linewidth=2, solid_capstyle='round', zorder=2)
        ax.scatter(z['Effekt'], i, s=70, color=f, edgecolor='white', linewidth=1.5, zorder=3)
    for urteil, f in farbe.items():
        if (tabelle['Urteil'] == urteil).any():
            ax.scatter([], [], s=70, color=f, label=urteil)
    ax.set_yticks(y, [f'{vorsatz}{k}  ({einsaetze[k]}×)' for k in tabelle.index])
    ax.set_ylim(len(tabelle) - 0.4, -0.6)
    ax.set_xlabel('schneller   ←   Sekunden je Runde gegenüber '
                  f'{vergleich}   →   langsamer')
    ax.set_title(f'{titel}\n'
                 f'Punkt = Schätzung ohne {ohne}, Linie = 90-%-Bereich, '
                 '(n×) = Einsätze', fontsize=13)
    ax.grid(True, axis='x', color='#e7e7e7')
    ax.set_axisbelow(True)
    for seite in ('top', 'right', 'left'):
        ax.spines[seite].set_visible(False)
    ax.tick_params(axis='y', length=0)
    ax.legend(loc='upper right', frameon=False)
    plt.tight_layout()
    plt.savefig(datei, dpi=DPI, bbox_inches='tight')


# -----------------------------------------------------------------------------
# 5. Ablauf
# -----------------------------------------------------------------------------

def main(anzeigen=PLOT_ANZEIGEN):
    """Rechnet alles neu. Gibt (alle Einsätze, Modell, Karttabelle) zurück."""
    print('Lese Rennen ...')
    alle = ordne_personen_zu(sammle_einsaetze())
    d = alle[alle['Gewertet']]
    abgestellt = alle.loc[alle['Abgestellt'], 'Kart']

    karts_je_person = d.groupby('Person')['Kart'].nunique()
    verbinder = int((karts_je_person > 1).sum())
    if d['Rennen'].nunique() < 2 or verbinder < 3:
        raise SystemExit('Noch zu wenig Daten: Es braucht mehrere Rennen und mindestens drei '
                         'Personen, die in verschiedenen Karts gefahren sind.')

    m = Modell(d)
    # Erklären die Karts mehr als Zufall? (Likelihood-Quotient, 5-%-Schwelle 2,71)
    erkennbar = 2 * (m.guete - Modell(d, mit_kart=False).guete) > 2.71

    tabelle, fahrer = mit_urteil(m.kart), mit_urteil(m.fahrer)

    print(f'\n{len(d)} Einsätze, {d["Kart"].nunique()} Karts, {d["Person"].nunique()} Personen, '
          f'davon {verbinder} in mehreren Karts')
    if len(abgestellt):
        print(f'{len(abgestellt)} Karts im Rennen abgestellt, '
              f'{"mitgewertet" if VOR_WECHSEL_WERTEN else "nicht gewertet"}: '
              + ', '.join(f'{k} ({n[:10]})' for k, n in zip(abgestellt, alle.loc[abgestellt.index, 'Rennen'])))
    print(f'Karteinfluss {"erkennbar" if erkennbar else "NICHT erkennbar (Werte nicht verwenden)"}: '
          f'Karts ±{m.streuung_kart:.2f} s, Fahrer ±{m.streuung_fahrer:.2f} s, '
          f'Zufall ±{m.streuung_rest:.2f} s je Runde\n')
    print(f'Karts, Stand der Saison {m.saison} (WINTER = {WINTER}):')
    for urteil in ('schnell', 'eher schnell', 'eher langsam', 'langsam'):
        auswahl = tabelle[tabelle['Urteil'] == urteil]
        if len(auswahl):
            print(f'  {urteil:<13}' + ', '.join(f'{k} ({z.Effekt:+.2f})'
                                               for k, z in zip(auswahl.index, auswahl.itertuples())))

    schreibe_datenbank(d, abgestellt, m, tabelle, fahrer, erkennbar)
    zeichne(tabelle, d['Kart'].value_counts(), GRAFIK_KARTS,
            f'Wie schnell sind die Karts? Stand: Saison {m.saison}',
            'Fahrereinfluss', 'Durchschnittskart', 'Kart ')
    # Wer nur einmal dabei war, steht im Blatt "Fahrer", aber nicht in der Grafik
    einsaetze = d['Person'].value_counts()
    mehrfach = fahrer[[einsaetze[p] > 1 for p in fahrer.index]]
    zeichne(mehrfach, einsaetze, GRAFIK_FAHRER, 'Wie schnell sind die Fahrer?',
            'Karteinfluss', 'Durchschnittsfahrer')
    print(f'\nGespeichert in {BASIS_PFAD}:')
    print(f'  {ERGEBNIS_DATEI.name}, {GRAFIK_KARTS.name}, {GRAFIK_FAHRER.name}')
    print(f'  Bitte prüfen: {NAMEN_DATEI.name} (gelbe Spalte "Person")')
    if anzeigen:
        plt.show()
    return alle, m, tabelle


if __name__ == '__main__':
    main()
