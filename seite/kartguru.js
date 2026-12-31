/* KartGuru: zeichnet Karts und Rennen aus den Dateien im Ordner "daten".
   Die Daten schreibt skripte/webdaten.py, hier muss für ein neues Rennen nichts geändert werden.
   Zeiten sind Tausendstelsekunden, Abstände Sekunden je Runde (minus = schneller). */
(function () {
  'use strict';
  var D = window.KARTGURU;
  var $ = function (id) { return document.getElementById(id); };
  if (!D || !D.karts) { $('ueberblick').textContent = 'Die Renndaten konnten nicht geladen werden.'; return; }

  var MONATE = ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'];
  var ZEILE = 36;                         // Höhe einer Tabellenzeile, wie in kartguru.css
  var karts = {}, nr = 0, kartAn, fahrerAn, rennen;
  D.karts.forEach(function (k) { karts[k.nr] = k; });

  /* ---------- Schreibweisen ---------- */
  function komma(x, stellen) { return x.toFixed(stellen).replace('.', ','); }
  function abweichung(x) { return x === null ? '–' : (x <= -0.005 ? '−' : x >= 0.005 ? '+' : '') + komma(Math.abs(x), 2); }
  function zeit(ms) {
    var min = Math.floor(ms / 60000);
    return min ? min + ':' + komma((ms - min * 60000) / 1000, 3).padStart(6, '0') : komma(ms / 1000, 3);
  }
  function datum(s) {
    var t = s.split('-');
    return (t[2] ? Number(t[2]) + '. ' : '') + MONATE[t[1] - 1] + ' ' + t[0];
  }
  function neu(art, klasse, text) {       // Text immer als Text einsetzen, nie als HTML
    var e = document.createElement(art);
    if (klasse) e.className = klasse;
    if (text !== undefined) e.textContent = text;
    return e;
  }
  function schild(nummer) {
    var b = neu('button', 'schild', nummer), k = karts[nummer];
    b.type = 'button';
    b.dataset.kart = nummer;
    b.dataset.u = k ? k.urteil : 'unklar';
    b.setAttribute('aria-label', 'Kart ' + nummer + (k ? ', ' + urteil(k) : ''));
    if (k) b.addEventListener('click', function () { zeigeKart(nummer); });
    else b.disabled = true;
    return b;
  }
  function urteil(k) { return k.urteil === 'unklar' ? 'noch unklar' : k.urteil; }

  /* ---------- Karts ---------- */
  function zeichneKarts() {
    var stufe = function (k) { return Math.round(k.sekunden * 10); };
    var alle = D.karts.map(stufe), von = Math.min.apply(null, alle), bis = Math.max.apply(null, alle);
    for (var s = von; s <= bis; s++) {
      var saeule = neu('div', 'saeule'), stapel = neu('div', 'stapel');
      D.karts.forEach(function (k) { if (stufe(k) === s) stapel.append(schild(k.nr)); });
      saeule.append(stapel, neu('div', 'wert', (s < 0 ? '−' : s > 0 ? '+' : '') + (s ? komma(Math.abs(s) / 10, 1) : '0')));
      $('saeulen').append(saeule);
    }
  }
  function zeigeKart(nummer) {
    var k = karts[nummer];
    if (!k) return;
    kartAn = nummer;
    markiereKart();
    var n = k.fahrer.length, weg = k.fahrer.filter(function (f) { return f[2]; }).length;
    $('kartinfo').replaceChildren(
      neu('h3', '', 'Kart ' + k.nr + ': ' + urteil(k)),
      neu('p', '', komma(Math.abs(k.sekunden), 2) + ' s je Runde ' + (k.sekunden < 0 ? 'schneller' : 'langsamer')
        + ' als das Durchschnittskart, Unsicherheit ±\u00a0' + komma(k.unsicher, 2) + '\u00a0s.'),
      neu('p', 'zahl', (n === 1 ? '1 Einsatz' : n + ' Einsätze') + (n ? ', zuletzt ' + datum(k.fahrer[0][0]) : '')
        + (weg ? '. Im Rennen abgestellt: ' + weg + '-mal, zählt nicht fürs Tempo.' : '')),
      neu('p', 'wer', k.fahrer.map(function (f) { return f[1] + ' (' + f[0].slice(5) + '/' + f[0].slice(2, 4) + (f[2] ? ', abgestellt' : '') + ')'; }).join(', ')));
  }
  function markiereKart() {
    document.querySelectorAll('.schild').forEach(function (b) { b.setAttribute('aria-pressed', String(Number(b.dataset.kart) === kartAn)); });
  }

  /* ---------- Fahrer: je Fahrer eine Spur, weiter rechts = schneller ---------- */
  function zeichneFahrer() {
    var F = D.fahrer || [];
    if (!F.length) return;
    // Ausschnitt so wählen, dass alle Autos und der Median auf die Strecke passen
    var werte = F.map(function (f) { return f.sekunden; }).concat(0);
    var vorn = Math.min.apply(null, werte) - 0.13, hinten = Math.max.apply(null, werte) + 0.08;
    var ort = function (s) { return ((hinten - s) / (hinten - vorn)).toFixed(4); };
    $('fahrervergleich').hidden = false;
    $('fahreralle').textContent = 'aller ' + D.fahrerAlle + ' Fahrer und Teams';
    $('strecke').style.setProperty('--median', ort(0));
    F.forEach(function (f, i) {
      var z = neu('li'), wer = neu('div', 'wer-vorn'), spur = neu('div', 'spur'), bild = neu('img', 'auto');
      wer.append(neu('span', 'rang', i + 1), neu('strong', '', f.name), neu('span', 'sek', abweichung(f.sekunden) + ' s'),
        neu('span', 'dazu', '±\u00a0' + komma(f.unsicher, 2) + '\u00a0s, ' + f.rennen + ' Rennen'));
      bild.src = 'seite/fahrer/' + f.bild;
      bild.alt = '';                      // Name und Wert stehen schon daneben
      bild.width = 560; bild.height = 320;
      bild.style.setProperty('--ort', ort(f.sekunden));
      spur.append(bild);
      z.append(wer, spur);
      $('strecke').append(z);
    });
    for (var s = Math.floor(hinten * 2); s >= Math.ceil(vorn * 2); s--) {
      var t = neu('span', s ? '' : 'mitte', s ? abweichung(s / 2).replace(/0$/, '') : 'Median');
      t.style.setProperty('--ort', ort(s / 2));
      $('skala').append(t);
    }
  }

  /* ---------- Rennen laden: nur die gewählte Datei, jede höchstens einmal ---------- */
  function titel(r) { return (r.team ? 'Teamrennen, ' : '') + datum(r.datum) + (r.lauf ? ', Lauf ' + r.lauf : ''); }
  function waehle(i, merken) {
    nr = i;
    var r = D.rennen[i];
    $('wahl').value = r.id;
    $('marke').textContent = i === 0 ? 'Letztes Rennen' : 'Ausgewähltes Rennen';
    $('t-rennen').textContent = titel(r);
    $('neuer').disabled = i === 0;
    $('aelter').disabled = i === D.rennen.length - 1;
    // Das Rennen steht in der Adresse: So lässt sich ein Link darauf verschicken
    if (merken) history.pushState(null, '', i === 0 ? location.pathname + location.search : '#' + r.id);
    if (D.geladen[r.id]) { zeichneRennen(r); return; }
    var s = document.createElement('script');
    s.src = 'daten/rennen/' + r.id + '.js';
    s.onload = function () { if (D.rennen[nr] === r) zeichneRennen(r); };
    s.onerror = function () {
      s.remove();
      if (D.rennen[nr] !== r) return;
      $('tafel').hidden = true;
      $('hinweis').textContent = '';
      $('fakten').textContent = 'Dieses Rennen konnte nicht geladen werden. Bitte die Seite neu laden.';
    };
    document.head.append(s);
  }
  function ausAdresse() {
    var i = D.rennen.findIndex(function (r) { return '#' + r.id === location.hash; });
    waehle(Math.max(0, i), false);
  }

  /* ---------- Rennen zeichnen ---------- */
  function zeichneRennen(kopf) {
    var R = D.geladen[kopf.id], F = R.fahrer;
    var laenge = Math.max.apply(null, F.map(function (f) { return f.runden.length; }));
    // Fehlt eine Zeit, wird für die Platzierung mit dem Median des Fahrers gerechnet
    var stand = F.map(function (f) {
      var da = f.runden.filter(Boolean).sort(function (a, b) { return a - b; }), summe = f.runde0 || 0;
      return f.runden.map(function (t) { summe += t || da[da.length >> 1]; return summe; });
    });
    // Ohne Runde 0 könnte Runde 1 die verkürzte Startrunde sein, sie zählt dann nicht als beste
    var beste = F.map(function (f) {
      return Math.min.apply(null, f.runden.slice(R.runde0 || f.runden.length < 2 ? 0 : 1).filter(Boolean));
    });
    var bi = beste.indexOf(Math.min.apply(null, beste));

    $('tafel').hidden = false;
    $('tafel').style.setProperty('--n', F.length);
    $('sp-name').textContent = kopf.team ? 'Team' : 'Fahrer';
    $('verlauf-links').textContent = 'Platz nach Runde 1';
    $('verlauf-rechts').textContent = 'Runde ' + laenge;
    $('hinweis').textContent = R.runde0 ? '' : 'Für dieses Rennen fehlt Runde 0. Runde 1 zählt deshalb nicht als beste Runde.';
    $('fakten').textContent = F.length + (kopf.team ? ' Teams, ' : ' Fahrer, ') + laenge + ' Runden. Schnellste Runde: '
      + zeit(beste[bi]) + ' von ' + F[bi].name + ' in Kart ' + F[bi].kart + '.';

    $('zeilen').replaceChildren.apply($('zeilen'), F.map(function (f, i) {
      var rueckstand = F[0].runden.length - f.runden.length, z = neu('tr'), name = neu('th', 'l'), knopf = neu('button', 'fahrer', f.name);
      name.scope = 'row';
      knopf.type = 'button';
      knopf.title = f.name;
      knopf.addEventListener('click', function () { markiereFahrer(fahrerAn === i ? -1 : i); });
      name.append(knopf);
      var kart = neu('td');
      kart.append(schild(f.kart));
      z.append(neu('td', '', i + 1), kart, name, neu('td', 'breit', f.runden.length), neu('td', 'breit', zeit(beste[i])),
        neu('td', '', i === 0 ? '–' : rueckstand ? '−' + rueckstand + ' Rd.' : '+' + zeit(stand[i][laenge - 1] - stand[0][laenge - 1])),
        neu('td', 'breit', abweichung(f.tempo)), neu('td', 'breit', abweichung(f.ohneKart)));
      return z;
    }));

    // Verlauf: je Fahrer eine Linie, die in seiner Tabellenzeile endet
    var x = function (l) { return (laenge > 1 ? l / (laenge - 1) * 940 : 0).toFixed(1); };
    var y = function (platz) { return (platz - 0.5) * ZEILE; };
    rennen = {
      fahrer: F,
      linien: stand.map(function (s, i) {
        return s.map(function (t, l) {
          var platz = l === s.length - 1 ? i + 1 : 1 + stand.filter(function (a) { return a[l] < t; }).length;
          return (l ? 'L' : 'M') + x(l) + ' ' + y(platz);
        }).join('') + 'L1000 ' + y(i + 1);
      })
    };
    var raster = '';
    for (var l = 10; l < laenge; l += 10) raster += 'M' + x(l - 1) + ' 0V' + F.length * ZEILE;
    $('verlauf').setAttribute('viewBox', '0 0 1000 ' + F.length * ZEILE);
    $('verlauf').querySelector('.raster').setAttribute('d', raster);
    markiereFahrer(F.findIndex(function (f) { return D.ich.indexOf(f.name) >= 0; }));
    markiereKart();
  }
  function markiereFahrer(i) {
    fahrerAn = i;
    $('verlauf').querySelector('.alle').setAttribute('d', rennen.linien.filter(function (_, k) { return k !== i; }).join(''));
    $('verlauf').querySelector('.gewaehlt').setAttribute('d', rennen.linien[i] || '');
    Array.prototype.forEach.call($('zeilen').rows, function (z, k) {
      z.toggleAttribute('data-an', k === i);
      z.querySelector('.fahrer').setAttribute('aria-pressed', String(k === i));
    });
  }

  /* ---------- Start ---------- */
  var einsaetze = D.karts.reduce(function (s, k) { return s + k.fahrer.length; }, 0), erstes = D.rennen[D.rennen.length - 1];
  $('ueberblick').textContent = 'Rennauswertung: ' + D.rennen.length + ' Kartrennen seit ' + datum(erstes.datum.slice(0, 7)) + ', '
    + einsaetze + ' Einsätze in ' + D.karts.length + ' Karts. Stand: ' + datum(D.stand) + '.';
  D.rennen.forEach(function (r) {
    var o = neu('option', '', datum(r.datum) + (r.team ? ', Teams' : ''));
    o.value = r.id;
    $('wahl').append(o);
  });
  $('wahl').addEventListener('change', function () { waehle(this.selectedIndex, true); });
  $('aelter').addEventListener('click', function () { if (nr < D.rennen.length - 1) waehle(nr + 1, true); });
  $('neuer').addEventListener('click', function () { if (nr > 0) waehle(nr - 1, true); });
  window.addEventListener('popstate', ausAdresse);
  $('saison').textContent = 'Stand: Saison ' + D.saison + ', ältere Rennen zählen für die Karts weniger.';
  zeichneKarts();
  zeigeKart(D.karts[0].nr);
  zeichneFahrer();
  ausAdresse();
}());
