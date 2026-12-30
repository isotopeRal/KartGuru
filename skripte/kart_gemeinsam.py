"""
Gemeinsame Funktionen für 55Runden.py und kart_datenbank.py
===========================================================
Muss im selben Ordner liegen wie die beiden Skripte. Wird nicht selbst gestartet.

  lade_rennen()   liest ein Tabellenblatt mit Rundenzeiten
  feld_median()   Tempo des Feldes zum Zeitpunkt jeder einzelnen Runde
  finde_kartwechsel()  wer mitten im Rennen auf ein Ersatzkart umgestiegen ist
"""

import datetime as dt
import re
import warnings
from pathlib import Path
from typing import NamedTuple

import numpy as np
import pandas as pd

_TRENNER = re.compile(r"[:'’′]")

def parse_rundenzeit(value, min_sekunden=20, max_sekunden=600):
    """Wandelt einen Zellwert in Sekunden um und prüft ihn auf Plausibilität."""
    gesamt, fehler = _in_sekunden(value)
    if fehler or np.isnan(gesamt):
        return gesamt, fehler
    # Die Prüfung gilt für ALLE Zellarten, also auch für reine Zahlen
    if gesamt < max(min_sekunden, 0.001):
        return np.nan, f'unplausibel (< {min_sekunden}s): {value!r} -> {gesamt:.3f}s'
    if gesamt > max_sekunden:
        return np.nan, f'unplausibel (> {max_sekunden}s): {value!r} -> {gesamt:.0f}s'
    return gesamt, None


def _in_sekunden(value):
    """
    Reine Umwandlung ohne Plausibilitätsprüfung.

    Unterstützt: 65.3 | 65,3 | 65;300 | 1:05,3 | 1'05.3 | 1'05"30 | 1:05:300
    sowie datetime.time und Timedelta (so liest pandas Excel-Zeitformate).
    Gibt (sekunden, fehlergrund) zurück -- sekunden ist NaN im Fehlerfall.
    """
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return np.nan, None
    if pd.isna(value):
        return np.nan, None

    # Excel-Zeitformate
    if isinstance(value, dt.time):
        return (value.hour * 3600 + value.minute * 60
                + value.second + value.microsecond / 1e6), None
    if isinstance(value, dt.timedelta):
        return value.total_seconds(), None
    if isinstance(value, pd.Timestamp):
        return (value.hour * 3600 + value.minute * 60
                + value.second + value.microsecond / 1e6), None

    # Reine Zahl
    if isinstance(value, (int, float, np.integer, np.floating)):
        return float(value), None

    s = str(value).strip()
    if not s:
        return np.nan, None

    # Einheitliche Sonderzeichen
    s = (s.replace('’', "'").replace('′', "'")
          .replace('”', '"').replace('″', '"')
          .replace(';', ':'))

    # 1'05.30 -> ['1', '05.30'] | 00:01:00.26 -> ['00', '01', '00.26']
    teile = [t for t in _TRENNER.split(s) if t != '']
    if not teile or len(teile) > 3:
        return np.nan, f'nicht lesbar: {value!r}'

    # Im Sekundenteil sind " und , Dezimaltrenner (1'05"30 bzw. 65,3)
    teile = [t.replace('"', '.').replace(',', '.').replace(' ', '') for t in teile]

    try:
        zahlen = [float(t) for t in teile]
    except ValueError:
        return np.nan, f'nicht lesbar: {value!r}'

    # 1:05:300 meint 1:05,300 (Minuten:Sekunden:Tausendstel), nicht Stunden.
    # 00:01:05.3 bleibt dagegen Stunden:Minuten:Sekunden.
    if len(teile) == 3 and '.' not in teile[2] and zahlen[0] > 0:
        teile = [teile[0], f'{teile[1]}.{teile[2]}']
        zahlen = [float(t) for t in teile]

    # 59;098 oder 70',539: Drei Ziffern hinter dem Trenner sind Tausendstel,
    # das Trennzeichen ist also ein vertippter Dezimalpunkt.
    if len(teile) == 2 and re.fullmatch(r'\.?\d{3}', teile[1]):
        zahlen = [float(f"{teile[0]}.{teile[1].lstrip('.')}")]

    # Letztes Segment sind Sekunden, davor Minuten, davor Stunden
    gesamt = 0.0
    for faktor, zahl in zip([1, 60, 3600], reversed(zahlen)):
        gesamt += faktor * zahl
    return gesamt, None


class Rennen(NamedTuple):
    zeiten: pd.DataFrame   # Zeilen = Runden (ab erste_runde), Spalten = Fahrer
    runde0: pd.Series      # Zeit vom Start bis zur ersten Zeitnahme je Fahrer
    karts: pd.Series       # Kartnummer je Fahrer ('' = unbekannt)
    fehler: list           # nicht lesbare Werte: (Fahrer, Runde, Grund)


def lade_rennen(pfad: Path, blatt=0, erste_runde=1, min_sekunden=20,
                max_sekunden=600) -> Rennen:
    """
    Aufbau des Blatts: Zeile 1 = Namen, darunter Kopfzeilen (Kartnummer, Klasse ...),
    danach je Zeile eine Runde mit der Rundennummer in Spalte A.
    """
    if not Path(pfad).exists():
        raise FileNotFoundError(f'Excel-Datei nicht gefunden: {pfad}')
    df = pd.read_excel(pfad, sheet_name=blatt)
    fahrer = [str(f) for f in df.columns[1:]]
    df.columns = [df.columns[0]] + fahrer

    # Rundenzeilen sind alle Zeilen, in denen vorne eine Zahl steht
    runden = pd.to_numeric(df.iloc[:, 0], errors='coerce')
    gueltig = runden >= erste_runde
    roh = df.loc[gueltig, fahrer]
    roh.index = pd.Index(runden[gueltig].astype(int), name='Runde')

    doppelt = sorted(set(roh.index[roh.index.duplicated()]))
    luecken = sorted(set(range(erste_runde, max(roh.index, default=0) + 1)) - set(roh.index))
    if doppelt or luecken:
        print(f'WARNUNG ({Path(pfad).name}, {blatt}): Spalte A prüfen -- '
              f'doppelte Runden: {doppelt}, fehlende Runden: {luecken}')

    fehler, werte = [], {}
    for f in fahrer:
        spalte = []
        for runde, rohwert in roh[f].items():
            sekunden, grund = parse_rundenzeit(rohwert, min_sekunden, max_sekunden)
            if grund:
                fehler.append((f, runde, grund))
            spalte.append(sekunden)
        werte[f] = spalte
    zeiten = pd.DataFrame(werte, index=roh.index, columns=fahrer, dtype=float)

    # Runde 0 darf sehr kurz oder sehr lang sein (späterer Einstieg ins Rennen)
    zeile0 = df.loc[runden == 0, fahrer]
    runde0 = (zeile0.iloc[0].map(lambda w: _in_sekunden(w)[0]).astype(float)
              if len(zeile0) else pd.Series(np.nan, index=fahrer))

    # Kartnummer: erste Kopfzeile unter den Namen, "# 20" oder "#,20" -> "20"
    kopf = df.loc[runden.isna(), fahrer]
    karts = (kopf.iloc[0].map(lambda w: '' if pd.isna(w) else re.sub(r'\.0$|\D', '', str(w)))
             if len(kopf) else pd.Series('', index=fahrer))
    return Rennen(zeiten, runde0, karts, fehler)


def zeitachse(zeiten: pd.DataFrame, runde0: pd.Series):
    """
    Beginn und Ende jeder Runde in Sekunden seit dem Start.
    Fehlt mittendrin eine Zeit, wird sie dafür mit dem Median des Fahrers überbrückt.
    """
    voll = zeiten.copy()
    for f in voll.columns:
        letzte = voll[f].last_valid_index()
        if letzte is not None:
            voll.loc[:letzte, f] = voll.loc[:letzte, f].fillna(voll[f].median())
    ende = voll.cumsum() + runde0.reindex(voll.columns).fillna(0)
    return ende - voll, ende


def feld_median(zeiten: pd.DataFrame, runde0: pd.Series, cutoff=80, min_karts=5):
    """
    Für jede Runde jedes Fahrers: der Median der Rundenzeiten, die das Feld ZUR
    GLEICHEN UHRZEIT gefahren ist.

    Verglichen wird bewusst nicht Runde 30 mit Runde 30. Überrundete oder später
    gestartete Fahrer sind in "ihrer" Runde 30 viel später unterwegs, und bei
    einsetzendem Regen wäre dieser Vergleich falsch.

    cutoff:    Runden ab dieser Zeit (Boxenstopps) zählen nicht zum Feldtempo
    min_karts: sind weniger Karts auf der Strecke, gibt es keinen Wert (NaN)
    """
    beginn, ende = zeitachse(zeiten, runde0)
    tempo = zeiten.where(zeiten < cutoff)
    ergebnis = pd.DataFrame(np.nan, index=zeiten.index, columns=zeiten.columns)

    for f in zeiten.columns:
        mitte = ((beginn[f] + ende[f]) / 2).dropna()
        if mitte.empty:
            continue
        gleichzeitig = []
        for g in zeiten.columns:
            a, e = beginn[g].dropna().values, ende[g].dropna().values
            if not len(a):
                continue
            # In welcher Runde war Fahrer g in diesem Moment?
            i = np.searchsorted(a, mitte.values, side='right') - 1
            faehrt = (i >= 0) & (mitte.values < e[np.maximum(i, 0)])
            gleichzeitig.append(np.where(faehrt, tempo[g].values[np.maximum(i, 0)], np.nan))
        gleichzeitig = np.array(gleichzeitig)
        genug = (~np.isnan(gleichzeitig)).sum(axis=0) >= min_karts
        with warnings.catch_warnings():        # "All-NaN slice" ist hier harmlos
            warnings.simplefilter('ignore', RuntimeWarning)
            median = np.nanmedian(gleichzeitig, axis=0)
        ergebnis.loc[mitte.index, f] = np.where(genug, median, np.nan)
    return ergebnis


def finde_kartwechsel(r: Rennen, max_pause=240, spaeter_start=120) -> dict:
    """
    Steigt jemand im Rennen auf ein anderes Kart um, führt die Zeitnahme beide Karts
    als eigene Zeilen. Meist trägt nur eine davon den Fahrernamen, die andere heißt
    z.B. "Kart 79". Beides kommt vor:
      - Das ZWEITE Kart ist ohne Namen: Tobias steigt aus, kurz danach startet "Kart 79".
      - Das ERSTE Kart ist ohne Namen: "Kart 29" hört auf, kurz danach startet Benny.
    Zugeordnet wird über die Uhrzeit, und nur, wenn genau ein Fahrer passt.
    Gibt {'Kart 79': 'Tobias', 'Kart 29': 'Benny'} zurück. In welcher Reihenfolge die
    Karts gefahren wurden, sagt erstes_kart().

    max_pause:     höchstens so viele Sekunden zwischen Ausstieg und erster Zeitnahme
    spaeter_start: erst ab dieser Sekunde gilt eine erste Zeitnahme als Einstieg mitten
                   im Rennen (die normale Startrunde dauert rund eine Minute)
    Ohne Runde 0 in der Tabelle ist keine Zuordnung möglich.
    """
    _, ende = zeitachse(r.zeiten, r.runde0)
    schluss, start = ende.max(), r.runde0.reindex(r.zeiten.columns)
    ohne_namen = [n for n in r.zeiten.columns if re.fullmatch(r'Kart\W*\d+', n.strip())]
    benannt = [n for n in r.zeiten.columns if n not in ohne_namen]
    wechsel = {}
    for kart in ohne_namen:
        if np.isnan(start[kart]):
            continue
        if start[kart] >= spaeter_start:        # zweites Kart: Wer stieg kurz vorher aus?
            pause = start[kart] - schluss[benannt]
        else:                                   # erstes Kart: Wer stieg kurz danach ein?
            spaet = start[benannt]
            pause = spaet[spaet >= spaeter_start] - schluss[kart]
        kandidaten = pause[(pause > 0) & (pause <= max_pause)]
        if len(kandidaten) == 1:                # nur wenn es eindeutig ist
            wechsel[kart] = kandidaten.index[0]
    # Passt derselbe Fahrer zu mehreren Karts, ist es nicht eindeutig -> keines zuordnen
    fahrer = list(wechsel.values())
    return {kart: f for kart, f in wechsel.items() if fahrer.count(f) == 1}


def erstes_kart(r: Rennen, kart: str, fahrer: str) -> str:
    """Welche der beiden Zeilen eines Kartwechsels wurde zuerst gefahren?"""
    return kart if r.runde0[kart] < r.runde0[fahrer] else fahrer
