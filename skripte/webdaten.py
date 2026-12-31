"""
Webdaten: bereitet alle Rennen für die Seite KartGuru auf
=========================================================
BENUTZUNG
  Nach jedem neuen Rennen einmal starten (nach scan_import.py). Danach die geänderten
  Dateien zu GitHub hochladen, fertig.

WAS PASSIERT
  1. kart_datenbank.py rechnet Karts und Fahrer neu (Kart-Datenbank.xlsx, Grafiken).
  2. Der Ordner "daten" wird neu geschrieben:
       daten/rennen.js          Liste aller Rennen, das neueste zuerst
       daten/karts.js           Tempo jedes Karts und wer damit gefahren ist
       daten/fahrer.js          Tempo der Fahrer aus FAHRER, der schnellste zuerst
       daten/rennen/<id>.js     alle Rundenzeiten eines Rennens
     Die Seite lädt zuerst die beiden Übersichten und danach nur das gewählte Rennen.

ÖFFENTLICH WERDEN NUR
  Namen, wie sie auf dem Ausdruck stehen (erste Zeile der Rennen-Datei). Die Spalte "Person"
  aus Fahrernamen.xlsx wird nur zum Rechnen benutzt und nicht in den Ordner "daten" geschrieben.
  Einzige Ausnahme sind die Personen, die unten bei FAHRER eingetragen sind.
"""

import datetime as dt
import json
import re

import numpy as np

import kart_datenbank
from kart_gemeinsam import erstes_kart, finde_kartwechsel, lade_rennen

# =============================================================================
# KONFIGURATION
# =============================================================================

# Diese Namen hebt die Seite in jedem Rennen von selbst hervor (du und deine Teams).
ICH = ['Ralf', 'Last Lap Heroes']

# Fahrer im Vergleich "Wer fährt vorn?": 'Name wie in der Spalte Person der
# Fahrernamen.xlsx': 'Bild im Ordner seite/fahrer'. Das Bild ist 560 x 320 Pixel groß, hat
# einen durchsichtigen Hintergrund, und das Auto fährt nach rechts.
# Neue Fahrer nur eintragen, wenn sie einverstanden sind: Die Seite ist öffentlich.
FAHRER = {
    'Ralf': 'ralf.webp',
    'Tobias': 'tobias.webp',
    'Frank S.': 'frank.webp',
    'Benny': 'benny.webp',
    'Björn': 'bjoern.webp',
    'Christian P.': 'christian.webp',
}

# =============================================================================
# ENDE KONFIGURATION
# =============================================================================

BASIS_PFAD = kart_datenbank.BASIS_PFAD
ZIEL = BASIS_PFAD / 'daten'


def als_json(wert) -> str:
    return json.dumps(wert, ensure_ascii=False, separators=(',', ':'))


def zeilenweise(liste) -> str:
    """Ein Eintrag je Zeile: So zeigt GitHub bei Änderungen genau, was neu ist."""
    return '[\n' + ',\n'.join(als_json(e) for e in liste) + '\n]'


def zerlege_namen(rennen: str):
    """'2024-08-17 Lauf 22' -> ('2024-08-17', 22, False), '2026-10 Team' -> ('2026-10', None, True)"""
    m = re.match(r'(20\d{2}-(?:0[1-9]|1[0-2])(?:-\d{2})?)(?!\d)(.*)', rennen)
    if not m:
        return None
    lauf = re.search(r'Lauf\s*(\d+)', m[2])
    return m[1], int(lauf[1]) if lauf else None, 'team' in m[2].lower()


def anzeigename(name: str, fahrer: str, zuerst: bool) -> str:
    """
    Name für die Seite. Nach einem Kartwechsel steht ein Kart ohne Namen in der Tabelle,
    fahrer ist dann derjenige, der es gefahren hat (sonst leer).
    """
    if fahrer:
        return f'{fahrer} ({"erstes Kart" if zuerst else "Ersatzkart"})'
    if re.fullmatch(r'(Kart|Spalte)\W*\d*', name.strip()):
        return 'ohne Namen'
    return re.sub(r'\.\d+$| \(#\d+\)$', '', name.strip())


def lies_rennen(rennen: str, einsaetze, kart_damals):
    """
    Alle Rundenzeiten eines Rennens in der Reihenfolge des Zieleinlaufs.
    kart_damals: Karteinfluss je Einsatz, so wie das Kart in dem Jahr war.
    """
    r = lade_rennen(BASIS_PFAD / kart_datenbank.RENNEN_ORDNER / f'{rennen}.xlsx')
    mit_runde0 = bool(r.runde0.notna().all())
    werte = {(z.Name, z.Kart): z for z in einsaetze[einsaetze['Rennen'] == rennen].itertuples()}
    wechsel = finde_kartwechsel(r)      # {Kart ohne Namen: Fahrer, der umgestiegen ist}
    fahrer = []
    for name in r.zeiten.columns:
        # Tausendstel als ganze Zahlen; fehlt mittendrin eine Zeit, steht dort null
        runden = [None if np.isnan(t) else round(t * 1000) for t in r.zeiten[name]]
        while runden and runden[-1] is None:
            runden.pop()
        if not runden:
            continue
        z = werte.get((name, r.karts[name]))
        fahrer.append({
            'name': anzeigename(name, wechsel.get(name, ''),
                                name in wechsel and erstes_kart(r, name, wechsel[name]) == name),
            'kart': int(r.karts[name] or 0),
            'tempo': round(z.Abstand, 3) if z and not np.isnan(z.Abstand) else None,
            'ohneKart': round(z.Abstand - kart_damals[z.Index], 3) if z and z.Gewertet else None,
            'runde0': round(r.runde0[name] * 1000) if mit_runde0 else None,
            'runden': runden,
            # Kart, aus dem der Fahrer im Rennen ausgestiegen ist (vermutlich defekt)
            **({'abgestellt': True} if z and z.Abgestellt else {}),
        })

    def rang(f):
        ersatz = float(np.median([t for t in f['runden'] if t]))
        return -len(f['runden']), (f['runde0'] or 0) + sum(t or ersatz for t in f['runden'])
    fahrer.sort(key=rang)
    return mit_runde0, fahrer


def fahrer_vergleich(einsaetze, modell):
    """
    Tempo der Personen aus FAHRER, der schnellste zuerst. Null ist der Median aller Fahrer:
    Die eine Hälfte ist schneller (minus), die andere langsamer (plus).
    """
    alle = modell.fahrer
    mitte = alle['Effekt'].median()
    anzahl = einsaetze.loc[einsaetze['Gewertet'], 'Person'].value_counts()
    liste = []
    for name, bild in FAHRER.items():
        if name not in alle.index:
            print(f'  NICHT IM FAHRERVERGLEICH: {name} (steht nicht in der Spalte "Person")')
            continue
        if not (BASIS_PFAD / 'seite' / 'fahrer' / bild).exists():
            print(f'  BILD FEHLT: seite/fahrer/{bild}')
        liste.append({'name': name, 'bild': bild, 'sekunden': round(alle.at[name, 'Effekt'] - mitte, 3),
                      'unsicher': round(alle.at[name, 'Unsicher'], 3), 'rennen': int(anzahl[name])})
    return sorted(liste, key=lambda f: f['sekunden'])


def main():
    einsaetze, modell, tabelle = kart_datenbank.main(anzeigen=False)

    (ZIEL / 'rennen').mkdir(parents=True, exist_ok=True)
    liste, geschrieben, namen = [], set(), {}
    for rennen in sorted(einsaetze['Rennen'].unique(), reverse=True):
        teile = zerlege_namen(rennen)
        if teile is None or not (BASIS_PFAD / kart_datenbank.RENNEN_ORDNER / f'{rennen}.xlsx').exists():
            print(f'  NICHT AUF DER SEITE: {rennen} (Dateiname muss mit JJJJ-MM beginnen)')
            continue
        datum, lauf, team = teile
        mit_runde0, fahrer = lies_rennen(rennen, einsaetze, modell.kart_damals)
        kennung = re.sub(r'[^a-z0-9-]+', '_', rennen.lower().replace('lauf ', 'lauf-')).strip('_')
        kopf = {'id': kennung, 'datum': datum, 'lauf': lauf, 'team': team}
        text = (f'KARTGURU.geladen[{als_json(kennung)}]={{"runde0":{als_json(mit_runde0)},'
                f'"fahrer":{zeilenweise(fahrer)}}};\n')
        (ZIEL / 'rennen' / f'{kennung}.js').write_text(text, encoding='utf-8')
        geschrieben.add(f'{kennung}.js')
        liste.append(kopf)
        for f in fahrer:
            namen.setdefault(f['kart'], []).append(
                [datum[:7], f['name']] + ([True] if f.get('abgestellt') else []))
    # Dateien von Rennen entfernen, die es nicht mehr gibt
    for alt in (ZIEL / 'rennen').glob('*.js'):
        if alt.name not in geschrieben:
            alt.unlink()

    karts = [{'nr': int(nr), 'urteil': z['Urteil'], 'sekunden': round(z['Effekt'], 3),
              'unsicher': round(z['Unsicher'], 3), 'fahrer': namen.get(int(nr), [])}
             for nr, z in tabelle.iterrows()]
    (ZIEL / 'karts.js').write_text(f'KARTGURU.karts={zeilenweise(karts)};\n', encoding='utf-8')
    (ZIEL / 'fahrer.js').write_text(
        f'KARTGURU.fahrerAlle={len(modell.fahrer)};\n'
        f'KARTGURU.fahrer={zeilenweise(fahrer_vergleich(einsaetze, modell))};\n', encoding='utf-8')
    (ZIEL / 'rennen.js').write_text(
        f'window.KARTGURU={{"stand":"{dt.date.today():%Y-%m-%d}","saison":{modell.saison},"ich":{als_json(ICH)},'
        f'"geladen":{{}},"rennen":{zeilenweise(liste)}}};\n', encoding='utf-8')

    groesse = sum(p.stat().st_size for p in ZIEL.rglob('*.js')) / 1000
    print(f'\nSeite aktualisiert: {len(liste)} Rennen, {len(karts)} Karts, {groesse:.0f} KB in "daten"')
    print('  Vorschau: index.html doppelklicken. Danach zu GitHub hochladen.')


if __name__ == '__main__':
    main()
