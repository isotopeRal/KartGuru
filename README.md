# KartGuru

Rennauswertung für Leihkart-Rennen: Welches Kart ist schnell, und wie lief das letzte Rennen?

**Zur Seite:** https://isotoperal.github.io/KartGuru/

## Was die Seite zeigt

- **Karts:** Tempo jedes Karts gegenüber dem Durchschnittskart, das Können der Fahrer ist herausgerechnet. Ein Klick auf eine Startnummer zeigt Unsicherheit, Einsätze und Fahrer. Die Karts zeigen den Stand der neuesten Saison: Weil im Winter an ihnen geschraubt wird, zählen ältere Rennen weniger (`WINTER` in `skripte/kart_datenbank.py`). Steigt jemand im Rennen auf ein anderes Kart um, zählt das abgestellte nicht fürs Tempo, weil es vermutlich defekt war. Wie oft das vorkam, steht dabei.
- **Fahrer:** Wer fährt vorn? Tempo der Stammfahrer gegenüber dem Median aller Fahrer, ohne den Einfluss des Karts. Wer dort erscheint, steht mit seinem Bild (`seite/fahrer/`) in `skripte/webdaten.py` unter `FAHRER`.
- **Rennen:** Verlauf und Ergebnis des letzten Rennens, ältere über Liste oder Pfeile. Jedes Rennen hat eine eigene Adresse, z. B. `…/KartGuru/#2024-08-17_lauf-22`.
- Hell und dunkel (Tagschicht und Nachtschicht), am Rechner und auf dem Handy.

## Nach einem neuen Rennen

Alle Skripte laufen auf dem eigenen Rechner, nichts davon läuft bei GitHub.

1. Scan in den Ordner `Input` legen, in `skripte/scan_import.py` bei `SCAN_DATEIEN` eintragen und starten. In der neuen Datei unter `Rundenzeiten` Namen und gelbe Zellen prüfen, speichern und schließen.
2. `skripte/webdaten.py` starten. Es rechnet die Kart-Datenbank neu und schreibt den Ordner `daten`.
3. `index.html` doppelklicken und ansehen.
4. Im Terminal im Ordner `KartGuru` hochladen. Die Seite ist wenige Minuten später aktuell.

```bash
git add -A
git commit -m "Neues Rennen"
git pull --rebase
git push
```

`skripte/55Runden.py` zeichnet zusätzlich ausführliche Grafiken zu einem Rennen in den Ordner `Auswertungen` (nur lokal).

Taucht ein Fahrer mehrfach oder in anderer Schreibweise auf, in `Fahrernamen.xlsx` die gelbe Spalte „Person“ anpassen und `webdaten.py` noch einmal starten.

## Einrichten

Python 3.11 oder neuer. Im Terminal im Ordner `KartGuru` eine eigene Umgebung anlegen und die Pakete dort installieren:

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

In PyCharm danach als Interpreter `.venv/bin/python` aus diesem Ordner wählen. Nicht einfach `pip install` im Terminal aufrufen: Steht vorne `(base)`, landen die Pakete im allgemeinen Anaconda und können dort andere Programme stören.

### Hochladen einrichten

Einmal je Rechner. Der Mac meldet sich mit einem SSH-Schlüssel bei GitHub an, das Passwort gilt im Terminal nicht.

```bash
ssh-keygen -t ed25519
pbcopy < ~/.ssh/id_ed25519.pub
```

Den kopierten Schlüssel auf GitHub unter [Settings → SSH and GPG keys → New SSH key](https://github.com/settings/ssh/new) einfügen. Danach im Ordner `KartGuru`:

```bash
git remote set-url origin git@github.com:isotopeRal/KartGuru.git
git config user.name "Ralf"
git config user.email "isotopeRal@users.noreply.github.com"
ssh -T git@github.com
```

## Aufbau

| Pfad | Inhalt |
|---|---|
| `index.html`, `seite/` | die Seite: Aufbau, Aussehen, Logik |
| `daten/rennen.js` | Liste aller Rennen, das neueste zuerst. Daraus entsteht die Auswahl |
| `daten/karts.js` | Tempo jedes Karts und wer damit gefahren ist |
| `daten/fahrer.js` | Tempo der Fahrer aus dem Vergleich |
| `daten/rennen/<id>.js` | alle Rundenzeiten eines Rennens (rund 9 KB), wird erst bei Auswahl geladen |
| `Rundenzeiten/` | die geprüften Rennen als Excel, eine Datei je Rennen. Der Name beginnt mit `JJJJ-MM`, möglichst mit Tag |
| `skripte/` | `scan_import.py` (Scan zu Excel), `kart_datenbank.py` (Karts und Fahrer trennen), `webdaten.py` (Ordner `daten` schreiben), `55Runden.py` (Grafiken eines Rennens), `kart_gemeinsam.py` (gemeinsame Funktionen) |

Den Ordner `daten` nicht von Hand ändern, `webdaten.py` schreibt ihn jedes Mal neu.

**Nur lokal, nicht hochladen:** `Input`, `Auswertungen`, `Fahrernamen.xlsx`, `Kart-Datenbank.xlsx` und die beiden Vergleichsgrafiken. Sie stehen in `.gitignore`. Das wirkt bei Git, GitHub Desktop und PyCharm, aber nicht beim Hochladen über die GitHub-Webseite.

## Design

KartGuru sieht aus wie die [Website](https://isotoperal.github.io/website/) und lädt von dort Farben, Schriften, Logos und den Umschalter Tagschicht/Nachtschicht (`website/design/`). Was nur KartGuru betrifft (Schicht „Asphalt“ mit Randstein), steht in `seite/kartguru.css`. Ohne Internet läuft die Seite mit einfacherem Aussehen weiter (`seite/ersatz.css`).

Wen die Seite von selbst hervorhebt, steht in `skripte/webdaten.py` unter `ICH`.
