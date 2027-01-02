// Cluster B8 (2027-01-02): Zweige der exportierten Geometrie-/ViewPlan-Helfer
// und von deriveEventLabelFromNode. Ziel-Records (gaps-6): 835-837
// (resolveCalendarViewPlan), 1488-1509 (mapYToClockTime), 1612/1629 +
// 1663 (deriveEventLabelFromNode/chipTitle-norm).
//
// STRUKTURELL UNERREICHBAR (Beweis, hier dokumentiert statt erzwungen):
// - 1621-Wahr / 1623-'geometry-date' / 1624-Wahr / 1628-Wahr:
//   Jeder nicht-leere node.text wird in sources gepusht (1603-1604). Laeuft
//   der sources-Loop mit Event-Signatur (timeRange|allDay) VOLLENT, wird
//   innerhalb zurueckgeliefert (1607 Datum / 1613 geo / 1614 no-date).
//   Darum erreicht Code ab 1618 NUR Text OHNE Signatur: re.allDay.test(text)
//   ist dann noetig falsch (1620/1621-Falsch-Seite), hasSignature(text)
//   falsch (1624-Falsch) und isTimeOnly falsch (1627/1628-Falsch). Die
//   WAHR-Seiten von 1621, 1624, 1628 und der 'geometry-date'-Zweig von 1623
//   sind damit unerreichbar — keine Testluecke, sondern toter Branch.
// - 1509-Wahr-Seite (px>0 && last && ys > last.top+tol): wird nur ausgefuehrt,
//   wenn best===null, also ALLE Raster-tops > ys+tolerance sind. Dann ist
//   last.top > ys+tol -> ys > last.top+tol kann nicht wahr sein. Kurzschluss.
import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { resolveCalendarViewPlan, mapYToClockTime, deriveEventLabelFromNode } from '../src/owa.js';

describe('resolveCalendarViewPlan: Normalisierungs-Rechtsasten (Records 835-837)', () => {
  test('fehlende start/end -> leerer String (beide ||-Rechtsasten je Zeile)', () => {
    const r = resolveCalendarViewPlan({});
    assert.equal(r.reason, 'invalid-range-defer-to-week');
    assert.equal(r.startDate, '', 'normalize(undefined) -> undefined -> start -> "" (835)');
    assert.equal(r.endDate, '');
    assert.equal(r.sameWeek, false);
    assert.deepEqual(r.months, []);
  });

  test('unparsbare Werte bleiben als Rohwerte erhalten (Validierung spaeter)', () => {
    const r = resolveCalendarViewPlan({ start: 'Unsinn', end: 'Mumpitz' });
    assert.equal(r.reason, 'invalid-range-defer-to-week');
    assert.equal(r.startDate, 'Unsinn');
    assert.equal(r.endDate, 'Mumpitz');
    assert.equal(r.view, 'week', 'ungueltige Range defensiv in die Wochenansicht');
  });

  test('view "" und null fallen auf auto zurueck (837-Rechtsaste)', () => {
    assert.equal(resolveCalendarViewPlan({ start: '2027-01-04', end: '2027-01-08', view: '' }).reason, 'single-week');
    assert.equal(resolveCalendarViewPlan({ start: '2027-01-04', end: '2027-01-08', view: null }).reason, 'single-week');
    assert.equal(resolveCalendarViewPlan({ start: '2027-01-04', end: '2027-01-15', view: '' }).reason, 'multi-week');
  });
});

describe('mapYToClockTime: Raster-Qualitaet und Jenseits-Fortschreibung (Records 1488-1509)', () => {
  test('null-Eintrag wird uebersprungen; label/text sind gueltige Zeitquellen', () => {
    const ruler = [null, { label: '09:00', top: 60 }, { text: '10:00', top: 120 }];
    // 1488-continue fuer null; 1489-Rechtsasten: entry.time fehlt -> label,
    // dann fehlen time UND label -> text.
    assert.equal(mapYToClockTime(ruler, 100), '10:00');
  });

  test('Chip knapp unter der letzten Linie, Fortschritt < halbe Stunde -> best.time (1504-Falsch)', () => {
    // ys=110 liegt 10px unter top=100 (tol 5 -> Fortschreibung noetig),
    // steps=round(10/100)=0 -> KEINE Addition, best.time bleibt stehen.
    const ruler = [{ time: '09:00', top: 100 }];
    assert.equal(mapYToClockTime(ruler, 110, { tolerancePx: 5, hourPx: 100 }), '09:00');
  });

  test('Chip weit ueber dem Raster: belegtes hourPx (1508-Linksaste), ys nicht unter last -> null', () => {
    const ruler = [{ time: '09:00', top: 500 }, { time: '10:00', top: 560 }];
    // best=null (alle tops > 100+24); px=60 (Linksaste 1508);
    // 100 > 560+60? nein -> 1509-Falsch -> null (nie geraten).
    assert.equal(mapYToClockTime(ruler, 100, { hourPx: 60 }), null);
  });

  test('Chip weit ueber dem Raster ohne hourPx -> estimateHourPx (1508-Rechtsaste)', () => {
    const ruler = [{ time: '09:00', top: 500 }, { time: '10:00', top: 560 }];
    // estimateHourPx = Median-Abstand 60 > 0; ys 100 nicht unter last(560)+tol -> null.
    assert.equal(mapYToClockTime(ruler, 100), null);
  });

  test('best=null und keine Stundenhöhe belegbar (1 Eintrag) -> px=0-Kurzschluss', () => {
    const ruler = [{ time: '09:00', top: 500 }];
    // estimateHourPx braucht >=2 gueltige tops -> 0 -> 1509-Operand-1 falsch -> null.
    assert.equal(mapYToClockTime(ruler, 100), null);
  });
});

describe('deriveEventLabelFromNode: Signatur-Quellen und Geometrie-Grenzen (Records 1612, 1629, 1663)', () => {
  // Gleiche Geometrie-Basis wie unit.test.mjs (Spalten 100/200/300, Raster
  // 8-13 Uhr ab top 200, Wochenstart Montag 2026-09-28).
  const columns = [100, 200, 300].map((left) => ({ left, width: 100 }));
  const ruler = [8, 9, 10, 11, 12, 13].map((h, i) => ({ time: `${String(h).padStart(2, '0')}:00`, top: 200 + i * 60 }));
  const geo = { columns, ruler, weekStartIso: '2026-09-28' };
  const node = (over = {}) => ({
    tag: 'DIV', role: null, cls: 'ms-Cal-event',
    ariaLabel: '', title: '', text: '', data: null, inGrid: true,
    rect: { left: 250, top: 620, width: 90, height: 150, x: 250, y: 620 },
    area: true, offsetParentNull: true, ...over
  });

  test('Aria-Signatur OHNE Datum: Nicht-All-Day geht ueber geometryLabel (1612-Rechtsaste)', () => {
    // 'Sync, 10:00 to 11:00' hat Zeitfenster-Signatur aber kein Datum ->
    // 1610-Falsch -> geometryLabel; ohne inGrid -> null -> ehrliches no-date.
    const r = deriveEventLabelFromNode(node({ ariaLabel: 'Sync, 10:00 to 11:00', inGrid: false }));
    assert.equal(r.reason, 'no-date');
    assert.equal(r.source, 'aria-label');
    assert.equal(r.label, null);
  });

  test('Aria-Signatur OHNE Datum, all-day: geometryAllDayLabel-Weg (1612-Linksaste)', () => {
    const r = deriveEventLabelFromNode(node({ ariaLabel: 'Urlaub, all day', inGrid: false }));
    assert.equal(r.reason, 'no-date');
    assert.equal(r.source, 'aria-label');
  });

  test('Aria-Signatur ohne Datum MIT vollstaendiger Geometrie -> Label+geometry-date (1613)', () => {
    // Chip in Spalte 250 (Index 1 = Dienstag), top 620 -> 15:00-Fortschreibung.
    // chipTitle brauchte eine Quelle OHNE Uhrzeit — der title liefert 'Team-Sync'.
    const r = deriveEventLabelFromNode(node({ ariaLabel: 'Sync, 10:00 to 11:00', title: 'Team-Sync', inGrid: true }), geo);
    assert.equal(r.reason, null);
    assert.equal(r.source, 'aria-label');
    assert.equal(r.timeSource, 'label+geometry-date');
    assert.match(r.label, /^Team-Sync, 15:00 to 17:30, /);
    assert.match(r.label, /Tuesday, September 29, 2026$/);
  });

  test('Text ohne Signatur, Geometrie-Bedingungen erfuellt, aber x ausserhalb -> geometry-incomplete (1629-Wahr)', () => {
    // rect.left 5000 liegt ausserhalb aller Spalten -> dateFromColumn null ->
    // geometryLabel null; 1629-Wahr-Seite meldet 'geometry-incomplete'
    // statt 'no-event-signature' (Diagnose-Qualitaet).
    const r = deriveEventLabelFromNode(
      node({ text: 'Block', inGrid: true, rect: { left: 5000, top: 620, width: 90, height: 150, x: 5000, y: 620 } }),
      geo
    );
    assert.equal(r.reason, 'geometry-incomplete');
    assert.equal(r.source, 'text');
    assert.equal(r.label, null);
  });

  test('Text ohne Signatur ausserhalb des Grids -> no-event-signature (1628-Falsch/1634)', () => {
    const r = deriveEventLabelFromNode(node({ text: 'Work week', inGrid: false }), geo);
    assert.equal(r.reason, 'no-event-signature');
    assert.equal(r.source, 'text');
  });

  test('chipTitle-norm: fehlende ariaLabel/title werden zu "" normalisiert (Record 1663)', () => {
    // ariaLabel/title bewusst als undefined (nicht '' — '' trifft die
    // Falsch-Seite): norm(null/undefined) laeuft ueber den rechten Ast des
    // Terners auf ''. Geometrie-Weg erfolgreich: chipTitle findet 'Block' im Text.
    const r = deriveEventLabelFromNode(
      node({ text: 'Block', inGrid: true, ariaLabel: undefined, title: undefined }),
      geo
    );
    assert.equal(r.reason, null);
    assert.equal(r.source, 'text');
    assert.equal(r.timeSource, 'geometry');
    assert.match(r.label, /^Block, /);
  });
});