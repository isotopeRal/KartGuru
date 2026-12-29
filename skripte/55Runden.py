"""
Rennauswertung Kart-Amateurrennen
=================================
Liest Rundenzeiten aus einer Excel-Datei und erzeugt eine Reihe von
Auswertungsgrafiken. Alle Einstellungen stehen im KONFIGURATION-Block.
Benötigt kart_gemeinsam.py im selben Ordner.
"""

import re
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from matplotlib.colors import LinearSegmentedColormap
from matplotlib.lines import Line2D

from kart_gemeinsam import feld_median, lade_rennen, zeitachse

# =============================================================================
# KONFIGURATION
# =============================================================================

# --- Datenquelle ---------------------------------------------------------
# BASIS_PFAD: Ordner, in dem die Excel-Datei liegt UND in dem der
# Ausgabeordner angelegt wird.
# Projektordner: der Ordner über "skripte". Wird automatisch gefunden.
BASIS_PFAD = Path(__file__).resolve().parent.parent
DATEI_NAME = 'Rundenzeiten/2026-10 Team.xlsx'
# None = erstes Blatt der Datei (passt für alle Dateien im Ordner Rundenzeiten)
TABELLENBLATT = None

# Ab welcher Runde ausgewertet wird. Runde 0 ist nur der Weg vom Start bis zur
# ersten Zeitnahme und keine volle Runde. Kopfzeilen (Kartnummer, Klasse, ...)
# werden automatisch erkannt: Dort steht in Spalte A keine Zahl.
ERSTE_RUNDE = 1

# --- Ausreißer & Filterung -----------------------------------------------
# Harter Cutoff: alles >= diesem Wert gilt als Boxenstop-/Ausfallrunde.
CUTOFF_SECONDS = 80

# Statistische Ausreißer je Fahrer (IQR-Methode).
# Kleinerer Faktor = strenger. 1.5 = Lehrbuch, 2.0-3.0 = großzügiger.
AUSREISSER_FAKTOR = 2.0

# True  -> Ausreißer werden aus ALLEN Auswertungen entfernt
#          (im Violinplot bleiben sie als X-Marker sichtbar)
# False -> Ausreißer bleiben überall drin, werden nur markiert
# ACHTUNG Teamrennen: Der Turn eines deutlich langsameren Fahrers zählt hier
# als "Ausreißer" und verschwindet komplett. Dort besser False einstellen.
AUSREISSER_ENTFERNEN = True

# Zeiten unterhalb dieser Schwelle gelten als Erfassungsfehler, nicht als
# Rundenzeit (z.B. falsch geparste Werte). Zum Deaktivieren auf 0 setzen.
MIN_PLAUSIBEL_SECONDS = 20
# Zeiten oberhalb davon werden als Tippfehler GEMELDET, statt still als Boxenstopp
# zu verschwinden (z.B. 58319 statt 58,319).
MAX_PLAUSIBEL_SECONDS = 600

# --- Auswertung -----------------------------------------------------------
# Reihenfolge / Ranking der Fahrer: 'median' | 'beste' | 'mittel' | 'feld' | 'excel'
# 'feld' = Abstand zum Feldmedian. Fairer bei Regen, Ausfällen und späterem Start.
SORTIERUNG = 'median'
# Wer weniger als diesen Anteil der meisten Runden gefahren ist, steht im Ranking
# hinten. Sonst gewinnt z.B. ein früher Ausfall, der nur im Trockenen fuhr.
MIN_RUNDEN_ANTEIL = 0.5
TOP_N = 8          # Anzahl Fahrer in den "Top-N"-Grafiken
TOP_N_BOXPLOT = 5  # Anzahl Fahrer im Detail-Boxplot

# Mindestanzahl gemeinsam gefahrener Runden, damit ein Korrelationswert
# zwischen zwei Fahrern überhaupt angezeigt wird.
MIN_UEBERLAPPUNG = 15

# Fahrer/Teams für die separate Detailauswertung am Ende.
SPEZIFISCHE_FAHRER = ['Last Lap Heroes', 'Band of Brothers', 'EF Racing', 'Christian']

# --- Abstand zum Feldmedian ------------------------------------------------
# Diese Fahrer werden im Verlauf hervorgehoben, zusätzlich zu SPEZIFISCHE_FAHRER
# (höchstens 6). Ist niemand davon im Rennen, sind es die ersten 5 des Rankings.
HERVORHEBEN = ['Ralf']
# Glättung der Verlaufslinien: Median über so viele Runden
GLAETTUNG = 5
# Weniger Karts gleichzeitig auf der Strecke -> kein Feldmedian
MIN_KARTS_FELD = 5
# True: Gleichlauf-Matrix ohne den gemeinsamen Trend (Wetter, Gummi auf der Strecke).
# Sonst zeigt sie bei Regen für alle Paare fast 1.
GLEICHLAUF_OHNE_FELD = True

# --- Darstellung ----------------------------------------------------------
# Farbskala der Heatmap wird aus diesen Quantilen der Daten abgeleitet,
# damit sie auf jeder Strecke funktioniert (vorher fest 55-70 s).
HEATMAP_QUANTILE = (0.02, 0.95)
# y-Achse des Violinplots, ebenfalls datengetrieben.
VIOLIN_QUANTILE = (0.01, 0.99)

SEED = 42          # Reproduzierbarer Jitter in den Streupunkten
DPI = 300
PLOTS_ANZEIGEN = True   # False = nur speichern, keine Fenster

# =============================================================================
# ENDE KONFIGURATION
# =============================================================================

rng = np.random.default_rng(SEED)


def slugify(text: str) -> str:
    """'Juni 2026' -> 'Juni_2026' (dateisystemtauglich)."""
    text = text.strip()
    text = (text.replace('ä', 'ae').replace('ö', 'oe').replace('ü', 'ue')
                .replace('Ä', 'Ae').replace('Ö', 'Oe').replace('Ü', 'Ue')
                .replace('ß', 'ss'))
    text = re.sub(r'[^\w\-]+', '_', text)
    return re.sub(r'_+', '_', text).strip('_') or 'Auswertung'


DATEI_PFAD = BASIS_PFAD / DATEI_NAME
if TABELLENBLATT is None:
    TABELLENBLATT = pd.ExcelFile(DATEI_PFAD).sheet_names[0]

# Heißen Datei und Blatt gleich, reicht der Name im Ausgabeordner einmal
_namen = dict.fromkeys([slugify(DATEI_PFAD.stem), slugify(TABELLENBLATT)])
AUSGABE_PFAD = BASIS_PFAD / 'Auswertungen' / '__'.join(_namen)
AUSGABE_PFAD.mkdir(parents=True, exist_ok=True)


def speichern(dateiname: str) -> None:
    """Speichert die aktuelle Figure im Ausgabeordner."""
    ziel = AUSGABE_PFAD / dateiname
    plt.savefig(ziel, dpi=DPI, bbox_inches='tight')
    # Angezeigt werden alle Grafiken gemeinsam am Ende des Skripts
    if not PLOTS_ANZEIGEN:
        plt.close()


# =============================================================================
# 1. EINLESEN UND PARSEN
# =============================================================================

print(f'Datei       : {DATEI_PFAD}')
print(f'Tabellenblatt: {TABELLENBLATT}')
print(f'Ausgabeordner: {AUSGABE_PFAD}\n')

rundenzeiten_roh, runde0, kartnummern, parse_fehler = lade_rennen(
    DATEI_PFAD, TABELLENBLATT, ERSTE_RUNDE, MIN_PLAUSIBEL_SECONDS, MAX_PLAUSIBEL_SECONDS)
kart_numbers = list(rundenzeiten_roh.columns)

if parse_fehler:
    print(f'WARNUNG: {len(parse_fehler)} Wert(e) konnten nicht als Rundenzeit gelesen werden:')
    for kart, runde, grund in parse_fehler[:20]:
        print(f'  {kart} / Runde {runde}: {grund}')
    if len(parse_fehler) > 20:
        print(f'  ... und {len(parse_fehler) - 20} weitere')
    print()
else:
    print('Alle Zellwerte konnten gelesen werden.\n')

# =============================================================================
# 2. CUTOFF UND AUSREISSER -- einmal zentral, danach überall identisch
# =============================================================================

# 2a) Harter Cutoff (Boxenstops)
nach_cutoff = rundenzeiten_roh.mask(rundenzeiten_roh >= CUTOFF_SECONDS)

anzahl_cutoff = int(rundenzeiten_roh.notna().sum().sum() - nach_cutoff.notna().sum().sum())
print(f'Cutoff: Rundenzeiten >= {CUTOFF_SECONDS}s werden ignoriert '
      f'({anzahl_cutoff} Runde(n) gesamt)')
for kart in kart_numbers:
    diff = int(rundenzeiten_roh[kart].notna().sum() - nach_cutoff[kart].notna().sum())
    if diff:
        print(f'  {kart}: {diff} Runde(n)')


# 2b) Statistische Ausreißer je Fahrer (IQR)
def ausreisser_maske(df: pd.DataFrame, faktor: float) -> pd.DataFrame:
    """True, wo der Wert ein IQR-Ausreißer der jeweiligen Spalte ist."""
    q1 = df.quantile(0.25)
    q3 = df.quantile(0.75)
    iqr = q3 - q1
    unten = q1 - faktor * iqr
    oben = q3 + faktor * iqr
    return df.lt(unten, axis=1) | df.gt(oben, axis=1)


maske_ausreisser = ausreisser_maske(nach_cutoff, AUSREISSER_FAKTOR)
anzahl_ausreisser = int(maske_ausreisser.sum().sum())

# EIN Datensatz, auf dem ALLE folgenden Auswertungen rechnen.
if AUSREISSER_ENTFERNEN:
    rundenzeiten = nach_cutoff.mask(maske_ausreisser)
else:
    rundenzeiten = nach_cutoff.copy()

print(f'\nAusreißer (IQR, Faktor {AUSREISSER_FAKTOR}): {anzahl_ausreisser} Runde(n) '
      f'-- {"entfernt" if AUSREISSER_ENTFERNEN else "markiert, aber behalten"}')
for kart in kart_numbers:
    werte = nach_cutoff[kart][maske_ausreisser[kart]]
    if len(werte):
        print(f'  {kart}: {len(werte)} -> {np.round(werte.values, 2)}')

# 2c) Abstand zum Feldmedian: Wie viel schneller (-) oder langsamer (+) war die
# Runde als das Feld zur gleichen Uhrzeit? Wetter und Strecke fallen dabei heraus.
feldmedian = feld_median(rundenzeiten_roh, runde0, CUTOFF_SECONDS, MIN_KARTS_FELD)
feldabstand = rundenzeiten - feldmedian

# =============================================================================
# 3. RANKING -- echte Reihenfolge statt Excel-Spaltenreihenfolge
# =============================================================================

if SORTIERUNG not in ('median', 'beste', 'mittel', 'feld', 'excel'):
    raise SystemExit(f"SORTIERUNG '{SORTIERUNG}' unbekannt: 'median', 'beste', 'mittel', 'feld' oder 'excel'")

kennzahl = {
    'median': rundenzeiten.median(),
    'beste': rundenzeiten.min(),
    'mittel': rundenzeiten.mean(),
    'feld': feldabstand.median(),
}.get(SORTIERUNG)

if kennzahl is None:  # 'excel' -> Originalreihenfolge
    kart_order = [k for k in kart_numbers if rundenzeiten[k].notna().any()]
    ranking_label = 'Excel-Reihenfolge'
else:
    kart_order = list(kennzahl.dropna().sort_values().index)
    ranking_label = {'median': 'Median', 'beste': 'beste Runde',
                     'mittel': 'Mittelwert', 'feld': 'Abstand zum Feldmedian'}[SORTIERUNG]

if not kart_order:
    raise SystemExit('Keine auswertbaren Rundenzeiten gefunden -- '
                     'bitte Tabellenblatt prüfen (Spalte A muss die Rundennummern enthalten).')

# Fahrer mit zu wenigen Runden ans Ende stellen (Reihenfolge sonst unverändert).
# Gezählt werden alle gefahrenen Runden, auch Boxenstopps und Ausreißer.
gefahren = rundenzeiten_roh[kart_order].notna().sum()
mindestrunden = MIN_RUNDEN_ANTEIL * gefahren.max()
zu_wenige = [k for k in kart_order if gefahren[k] < mindestrunden]
if zu_wenige and kennzahl is not None:
    kart_order = [k for k in kart_order if k not in zu_wenige] + zu_wenige
    print(f'\nWeniger als {mindestrunden:.0f} Runden, daher am Ende des Rankings: {zu_wenige}')

print(f'\nRanking (nach {ranking_label}):')
for platz, kart in enumerate(kart_order, start=1):
    daten = rundenzeiten[kart].dropna()
    print(f'  {platz:2d}. {kart:<25} Median {daten.median():6.2f}s | '
          f'Beste {daten.min():6.2f}s | Feld {feldabstand[kart].median():+5.2f}s | n = {len(daten)}')

# Long-Format für seaborn
melted = (rundenzeiten[kart_order]
          .reset_index()
          .melt(id_vars='Runde', var_name='Kartnummer', value_name='Rundenzeit')
          .dropna(subset=['Rundenzeit']))

ausreisser_long = (nach_cutoff[kart_order].where(maske_ausreisser[kart_order])
                   .reset_index()
                   .melt(id_vars='Runde', var_name='Kartnummer', value_name='Rundenzeit')
                   .dropna(subset=['Rundenzeit']))

# =============================================================================
# 4. VIOLINPLOT
# =============================================================================

basis_farben = ['#e67e22', '#c0392b', '#2980b9', '#1abc9c', '#2ecc71',
                '#8e44ad', '#f1c40f', '#34495e']
palette = {kart: basis_farben[i % len(basis_farben)] for i, kart in enumerate(kart_order)}

plt.figure(figsize=(16, 9))
sns.violinplot(data=melted, x='Kartnummer', y='Rundenzeit', order=kart_order,
               hue='Kartnummer', hue_order=kart_order, palette=palette,
               legend=False, inner=None, cut=0, density_norm='width', linewidth=1)
plt.grid(True, axis='y', alpha=0.3)

for i, kart in enumerate(kart_order):
    kart_data = melted.loc[melted['Kartnummer'] == kart, 'Rundenzeit']
    if kart_data.empty:
        continue
    x_jitter = rng.normal(i, 0.05, size=len(kart_data))
    plt.scatter(x_jitter, kart_data, color='white', edgecolor='black',
                s=40, alpha=0.85, zorder=3)
    plt.hlines(kart_data.median(), i - 0.3, i + 0.3,
               colors='black', linewidth=2, zorder=4)
    plt.hlines(kart_data.mean(), i - 0.3, i + 0.3,
               colors='black', linewidth=2, linestyles='dashed', zorder=4)

for i, kart in enumerate(kart_order):
    out = ausreisser_long.loc[ausreisser_long['Kartnummer'] == kart, 'Rundenzeit']
    if not out.empty:
        plt.scatter([i] * len(out), out, color='red', marker='X', s=80,
                    edgecolor='black', linewidth=2, zorder=5, alpha=0.9)

y_unten = melted['Rundenzeit'].quantile(VIOLIN_QUANTILE[0]) - 1
y_oben = max(melted['Rundenzeit'].quantile(VIOLIN_QUANTILE[1]) + 1,
             ausreisser_long['Rundenzeit'].max() + 1 if not ausreisser_long.empty else 0)
plt.ylim(y_unten, y_oben)

plt.title(f'Verteilung der Rundenzeiten -- {TABELLENBLATT}\n'
          f'(sortiert nach {ranking_label}, Cutoff ≥{CUTOFF_SECONDS}s, '
          f'IQR-Faktor {AUSREISSER_FAKTOR})', fontsize=16)
plt.xlabel('Fahrer/Kart', fontsize=14)
plt.ylabel('Rundenzeit (Sekunden)', fontsize=14)
plt.xticks(rotation=75, fontsize=12)
plt.yticks(fontsize=12)
plt.legend(handles=[
    Line2D([0], [0], color='black', linewidth=2, label='Median'),
    Line2D([0], [0], color='black', linewidth=2, linestyle='dashed', label='Mittelwert'),
    Line2D([0], [0], marker='X', color='red', linewidth=0, markersize=10,
           markeredgecolor='black',
           label=f'Ausreißer (IQR ×{AUSREISSER_FAKTOR})'),
], loc='upper right')
plt.tight_layout()
speichern('01_violinplot.png')

# =============================================================================
# 5. HEATMAP
# =============================================================================

heatmap_data = rundenzeiten[kart_order].T
vmin = float(np.nanquantile(heatmap_data.values, HEATMAP_QUANTILE[0]))
vmax = float(np.nanquantile(heatmap_data.values, HEATMAP_QUANTILE[1]))

plt.figure(figsize=(20, 12))
sns.heatmap(heatmap_data.clip(lower=vmin, upper=vmax),
            cmap=sns.color_palette('YlOrRd', as_cmap=True),
            vmin=vmin, vmax=vmax, annot=False,
            cbar_kws={'label': 'Rundenzeit (Sekunden)'})
plt.title(f'Heatmap der Rundenzeiten -- {TABELLENBLATT}\n'
          f'(weiße Felder = gefilterte Runden, Skala {vmin:.1f}-{vmax:.1f}s)', fontsize=16)
plt.xlabel('Runde', fontsize=14)
plt.ylabel('Fahrer/Kart', fontsize=14)

tick_pos = range(0, len(heatmap_data.columns), 5)
plt.xticks([p + 0.5 for p in tick_pos],
           [str(heatmap_data.columns[p]) for p in tick_pos], rotation=0)
plt.tight_layout()
speichern('02_heatmap.png')

# =============================================================================
# 6. RUNDENZEIT-ENTWICKLUNG
# =============================================================================

plt.figure(figsize=(15, 8))
for kart in kart_order[:TOP_N]:
    daten = rundenzeiten[kart].dropna()
    plt.plot(daten.index, daten.values, label=kart,
             linewidth=2, marker='o', markersize=3, color=palette[kart])
plt.title(f'Rundenzeit-Entwicklung -- Top {TOP_N} nach {ranking_label}', fontsize=16)
plt.xlabel('Runde', fontsize=14)
plt.ylabel('Rundenzeit (Sekunden)', fontsize=14)
plt.legend(bbox_to_anchor=(1.05, 1), loc='upper left')
plt.grid(True, alpha=0.3)
plt.tight_layout()
speichern('03_entwicklung.png')

# =============================================================================
# 7. KONSISTENZ
# =============================================================================

consistency = rundenzeiten[kart_order].std().dropna().sort_values()
farben = ['green' if x < consistency.median()
          else 'orange' if x < consistency.quantile(0.75)
          else 'red' for x in consistency.values]

plt.figure(figsize=(12, 6))
plt.bar(range(len(consistency)), consistency.values, color=farben,
        edgecolor='black', alpha=0.85)
plt.title('Fahrer-Konsistenz (niedriger = konsistenter)\n'
          f'Standardabweichung, {"ohne" if AUSREISSER_ENTFERNEN else "inkl."} Ausreißer',
          fontsize=16)
plt.xlabel('Fahrer', fontsize=14)
plt.ylabel('Standardabweichung (Sekunden)', fontsize=14)
plt.xticks(range(len(consistency)), consistency.index, rotation=45, ha='right')
plt.grid(True, axis='y', alpha=0.3)
plt.tight_layout()
speichern('04_konsistenz.png')

# =============================================================================
# 8. DETAIL-BOXPLOT TOP-N
# =============================================================================

top_boxplot = kart_order[:TOP_N_BOXPLOT]
plt.figure(figsize=(12, 6))
sns.boxplot(data=melted[melted['Kartnummer'].isin(top_boxplot)],
            x='Kartnummer', y='Rundenzeit', order=top_boxplot,
            hue='Kartnummer', hue_order=top_boxplot, palette=palette, legend=False)
plt.title(f'Rundenzeiten-Vergleich -- schnellste {TOP_N_BOXPLOT} nach {ranking_label}',
          fontsize=16)
plt.xlabel('Fahrer', fontsize=14)
plt.ylabel('Rundenzeit (Sekunden)', fontsize=14)
plt.xticks(rotation=30, ha='right')
plt.grid(True, axis='y', alpha=0.3)
plt.tight_layout()
speichern('05_boxplot_top.png')

# =============================================================================
# 9. BESTE VS. SCHLECHTESTE ZEIT
# =============================================================================

best_worst = pd.DataFrame([
    {'Fahrer': kart,
     'Beste Zeit': rundenzeiten[kart].min(),
     'Schlechteste Zeit': rundenzeiten[kart].max(),
     'Differenz': rundenzeiten[kart].max() - rundenzeiten[kart].min()}
    for kart in kart_order if rundenzeiten[kart].notna().any()
]).sort_values('Beste Zeit').reset_index(drop=True)

x = np.arange(len(best_worst))
breite = 0.35
plt.figure(figsize=(14, 6))
plt.bar(x - breite / 2, best_worst['Beste Zeit'], breite,
        label='Beste Zeit', color='green', alpha=0.8)
plt.bar(x + breite / 2, best_worst['Schlechteste Zeit'], breite,
        label='Schlechteste Zeit', color='red', alpha=0.8)
plt.title('Beste vs. schlechteste Rundenzeit\n'
          f'({"ohne" if AUSREISSER_ENTFERNEN else "inkl."} Ausreißer, '
          f'Cutoff ≥{CUTOFF_SECONDS}s)', fontsize=16)
plt.xlabel('Fahrer', fontsize=14)
plt.ylabel('Rundenzeit (Sekunden)', fontsize=14)
plt.xticks(x, best_worst['Fahrer'], rotation=45, ha='right')
plt.ylim(best_worst['Beste Zeit'].min() - 2, best_worst['Schlechteste Zeit'].max() + 2)
plt.legend()
plt.grid(True, axis='y', alpha=0.3)
plt.tight_layout()
speichern('06_beste_vs_schlechteste.png')

# =============================================================================
# 10. HISTOGRAMME TOP-N
# =============================================================================

top_hist = kart_order[:TOP_N]
spalten = 4
zeilen = int(np.ceil(len(top_hist) / spalten))
fig, axes = plt.subplots(zeilen, spalten, figsize=(4 * spalten, 4 * zeilen),
                         squeeze=False)
axes = axes.flatten()

for i, kart in enumerate(top_hist):
    daten = rundenzeiten[kart].dropna()
    axes[i].hist(daten, bins=12, alpha=0.75, color=palette[kart], edgecolor='black')
    axes[i].axvline(daten.median(), color='red', linestyle='--', linewidth=2,
                    label=f'Median: {daten.median():.2f}s')
    axes[i].axvline(daten.mean(), color='orange', linestyle=':', linewidth=2,
                    label=f'Mittel: {daten.mean():.2f}s')
    axes[i].set_title(f'{i + 1}. {kart}', fontsize=12, fontweight='bold')
    axes[i].set_xlabel('Rundenzeit (s)', fontsize=10)
    axes[i].set_ylabel('Häufigkeit', fontsize=10)
    axes[i].legend(fontsize=8)
    axes[i].grid(True, alpha=0.3)

for j in range(len(top_hist), len(axes)):
    axes[j].set_visible(False)

plt.suptitle(f'Rundenzeit-Verteilungen -- Top {len(top_hist)} nach {ranking_label}',
             fontsize=16)
plt.tight_layout()
speichern('07_histogramme.png')

# =============================================================================
# 11. GLEICHLAUF-MATRIX (vormals "Korrelation")
# =============================================================================
# Korrelation misst NICHT, ob zwei Fahrer ähnlich schnell sind -- zwei Teams
# mit 60s und 70s Schnitt können r = 0.95 haben. Sie misst, ob beide in
# DENSELBEN Runden langsamer bzw. schneller werden: gemeinsamer Verkehr,
# Streckenzustand, Neutralisationen. Außerdem wird jetzt geprüft, auf wie
# vielen gemeinsamen Runden ein Wert überhaupt beruht.

corr_basis = (feldabstand if GLEICHLAUF_OHNE_FELD else rundenzeiten)[kart_order]
corr = corr_basis.corr(min_periods=MIN_UEBERLAPPUNG)

vorhanden = corr_basis.notna().astype(int)
ueberlappung = pd.DataFrame(vorhanden.T.values @ vorhanden.values,
                            index=kart_order, columns=kart_order)

zu_wenig = ueberlappung < MIN_UEBERLAPPUNG
corr = corr.mask(zu_wenig)

n_ausgeblendet = int((zu_wenig.values & ~np.eye(len(kart_order), dtype=bool)).sum() // 2)
print(f'\nGleichlauf-Matrix: {n_ausgeblendet} Fahrerpaar(e) ausgeblendet '
      f'(< {MIN_UEBERLAPPUNG} gemeinsame Runden)')

plt.figure(figsize=(12, 10))
maske = np.triu(np.ones_like(corr, dtype=bool)) | corr.isna().values
sns.heatmap(corr, mask=maske, annot=True, cmap='coolwarm', center=0,
            vmin=-1, vmax=1, square=True, fmt='.2f',
            cbar_kws={'label': 'Korrelationskoeffizient'})
# Paare mit zu wenig gemeinsamen Runden grau einfärben (nur untere Hälfte)
grau = zu_wenig.values & np.tril(np.ones(corr.shape, dtype=bool), k=-1)
if grau.any():
    sns.heatmap(np.where(grau, 1.0, np.nan), mask=~grau, cmap=['lightgrey'], cbar=False,
                square=True, xticklabels=corr.columns, yticklabels=corr.index)
plt.title(('Gleichlauf nach Abzug des Feldmedians\n' if GLEICHLAUF_OHNE_FELD
           else 'Gleichlauf der Rundenzeiten\n') +
          'Hoch = beide werden in denselben Runden langsamer (Verkehr, '
          'Streckenbedingungen).\n'
          f'Kein Maß für ähnliches Tempo. Graue Felder: < {MIN_UEBERLAPPUNG} '
          'gemeinsame Runden.', fontsize=13)
plt.xlabel('Fahrer', fontsize=14)
plt.ylabel('Fahrer', fontsize=14)
plt.xticks(rotation=45, ha='right')
plt.yticks(rotation=0)
plt.tight_layout()
speichern('08_gleichlauf_matrix.png')

# =============================================================================
# 12. DETAILAUSWERTUNG AUSGEWÄHLTER FAHRER
# =============================================================================

verfuegbar = [f for f in SPEZIFISCHE_FAHRER if f in kart_numbers]
fehlend = [f for f in SPEZIFISCHE_FAHRER if f not in kart_numbers]

if fehlend:
    print(f'\nWarnung: nicht in den Daten gefunden: {fehlend}')

if not verfuegbar:
    print(f'Keiner der angegebenen Fahrer gefunden. Verfügbar: {kart_numbers}')
else:
    spalten = 2
    zeilen = int(np.ceil(len(verfuegbar) / spalten))
    fig, axes = plt.subplots(zeilen, spalten, figsize=(7 * spalten, 5 * zeilen),
                             squeeze=False)
    axes = axes.flatten()
    genutzt = []

    for i, fahrer in enumerate(verfuegbar):
        daten = rundenzeiten[fahrer].dropna()
        if daten.empty:
            axes[i].set_visible(False)
            continue
        genutzt.append(axes[i])
        axes[i].hist(daten, bins=15, alpha=0.8,
                     color=palette.get(fahrer, f'C{i}'),
                     edgecolor='black', linewidth=1.2)
        axes[i].axvline(daten.median(), color='red', linestyle='--', linewidth=2,
                        label=f'Median: {daten.median():.2f}s')
        axes[i].axvline(daten.mean(), color='orange', linestyle=':', linewidth=2,
                        label=f'Mittel: {daten.mean():.2f}s')
        axes[i].set_title(f'{fahrer}\n(σ = {daten.std():.2f}s, n = {len(daten)} Runden)',
                          fontsize=13, fontweight='bold')
        axes[i].set_xlabel('Rundenzeit (Sekunden)', fontsize=11)
        axes[i].set_ylabel('Häufigkeit', fontsize=11)
        axes[i].legend(fontsize=10)
        axes[i].grid(True, alpha=0.3)

    # y-Achsen erst NACH der Schleife angleichen
    if genutzt:
        y_max = max(ax.get_ylim()[1] for ax in genutzt)
        for ax in genutzt:
            ax.set_ylim(0, y_max)

    for j in range(len(verfuegbar), len(axes)):
        axes[j].set_visible(False)

    plt.suptitle('Rundenzeit-Verteilungen: ' + ', '.join(verfuegbar) +
                 f'\n({TABELLENBLATT}, Cutoff ≥{CUTOFF_SECONDS}s, '
                 f'IQR-Faktor {AUSREISSER_FAKTOR})',
                 fontsize=15, fontweight='bold')
    plt.tight_layout()
    speichern('09_detail_fahrer.png')

# =============================================================================
# 13. ABSTAND ZUM FELDMEDIAN
# =============================================================================

BLAU, ROT, GRAU = '#257de0', '#dc3c3d', '#666666'
LINIENFARBEN = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17']

feld_order = list(feldabstand[kart_order].median().dropna().sort_values().index)
if not feld_order:
    print(f'\nKein Feldmedian: nie mindestens {MIN_KARTS_FELD} Karts gleichzeitig auf der Strecke.')
else:
    # --- Verlauf über die Rennzeit ---
    beginn, ende = zeitachse(rundenzeiten_roh, runde0)
    minuten = (beginn + ende) / 2 / 60
    glatt = feldabstand.rolling(GLAETTUNG, center=True, min_periods=2).median()

    hervor = [f for f in dict.fromkeys(HERVORHEBEN + SPEZIFISCHE_FAHRER) if f in feld_order][:6]
    hervor = hervor or [f for f in kart_order if f in feld_order][:5]
    fig, ax = plt.subplots(figsize=(15, 8))
    for kart in feld_order:
        ax.plot(minuten[kart], glatt[kart], color='#d5d5d5', linewidth=1, zorder=1)
    for farbe, kart in zip(LINIENFARBEN, hervor):
        ax.plot(minuten[kart], glatt[kart], color=farbe, linewidth=2.2, zorder=3,
                label=f'{kart} ({feldabstand[kart].median():+.2f} s)')
    ax.axhline(0, color=GRAU, linewidth=1.2, zorder=2)

    # Achse auf die üblichen Abstände begrenzen, schneller = oben
    grenze = max(1.0, float(np.nanquantile(np.abs(glatt.values), 0.93)))
    ax.set_ylim(grenze, -grenze)
    ax.set_xlim(0, float(np.nanmax(minuten.values)))
    ax.set_title(f'Abstand zum Feldmedian -- {TABELLENBLATT}\n'
                 f'0 = Tempo des Feldes zur gleichen Uhrzeit, Median über {GLAETTUNG} Runden, '
                 'grau = übriges Feld', fontsize=15)
    ax.set_xlabel('Rennzeit (Minuten)', fontsize=13)
    ax.set_ylabel('langsamer   ←   Sekunden pro Runde   →   schneller', fontsize=13)
    ax.grid(True, axis='y', color='#e7e7e7')
    ax.legend(title='Median im Rennen', loc='upper left', bbox_to_anchor=(1.01, 1), frameon=False)
    for seite in ('top', 'right'):
        ax.spines[seite].set_visible(False)
    plt.tight_layout()
    speichern('10_feldabstand_verlauf.png')

    # --- Heatmap ---
    grenze = max(0.5, float(np.nanquantile(np.abs(feldabstand[feld_order].values), 0.90)))
    plt.figure(figsize=(20, 0.45 * len(feld_order) + 3))
    ax = sns.heatmap(feldabstand[feld_order].T, center=0, vmin=-grenze, vmax=grenze,
                     cmap=LinearSegmentedColormap.from_list('feld', [BLAU, '#efefef', ROT]),
                     yticklabels=[f'{f}  {feldabstand[f].median():+.2f}' for f in feld_order],
                     cbar_kws={'label': 'Sekunden zum Feldmedian (blau = schneller)'})
    plt.title(f'Abstand zum Feldmedian je Runde -- {TABELLENBLATT}\n'
              'sortiert nach Median (Zahl neben dem Namen), weiße Felder = gefilterte Runden',
              fontsize=15)
    ticks = range(0, len(feldabstand.index), 5)
    plt.xticks([t + 0.5 for t in ticks], [str(feldabstand.index[t]) for t in ticks], rotation=0)
    plt.yticks(rotation=0)
    plt.xlabel('Runde', fontsize=13)
    plt.ylabel('')
    plt.tight_layout()
    speichern('11_feldabstand_heatmap.png')

# =============================================================================
# 14. STATISTIK-TABELLE
# =============================================================================

statistik = pd.DataFrame([
    {'Platz': platz,
     'Fahrer': kart,
     'Kart': kartnummern[kart],
     'Runden': int(rundenzeiten[kart].notna().sum()),
     'Beste': rundenzeiten[kart].min(),
     'Median': rundenzeiten[kart].median(),
     'Mittelwert': rundenzeiten[kart].mean(),
     'Schlechteste': rundenzeiten[kart].max(),
     'Std': rundenzeiten[kart].std(),
     'Spannweite': rundenzeiten[kart].max() - rundenzeiten[kart].min(),
     'Feldabstand': feldabstand[kart].median(),
     'Std Feldabstand': feldabstand[kart].std(),
     'Ausreißer': int(maske_ausreisser[kart].sum()),
     'Cutoff': int(rundenzeiten_roh[kart].notna().sum() - nach_cutoff[kart].notna().sum())}
    for platz, kart in enumerate(kart_order, start=1)
])

print(f'\nGesamtstatistik ({TABELLENBLATT}):')
print('=' * 130)
print(statistik.to_string(index=False, float_format='%.2f'))

csv_pfad = AUSGABE_PFAD / 'statistik.csv'
statistik.to_csv(csv_pfad, index=False, sep=';', decimal=',', encoding='utf-8-sig')

print(f'\nFertig. Alle Grafiken und die Statistik liegen in:\n  {AUSGABE_PFAD}')

# Alle Grafikfenster gemeinsam öffnen
if PLOTS_ANZEIGEN:
    plt.show()
