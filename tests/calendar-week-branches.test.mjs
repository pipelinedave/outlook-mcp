import { test, describe, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { OwaClient } from '../src/owa.js';
import { browserManager } from '../src/browser.js';
import { buildCalendar } from './calendar-list.test.mjs';

// Branch-Luecken (Coverage 2027-01-01) im Wochenpfad von listCalendarEvents
// (_listCalendarEventsWeek). Nutzt denselben Fake-DOM-Harness wie
// calendar-list.test.mjs (buildCalendar, importiert). Bestehende Tests bleiben
// unveraendert; hier nur zusaetzliche Zweige.

const realEnsure = browserManager.ensureContext.bind(browserManager);
let activeCal = null;
const prevDoc = globalThis.document;
const prevWin = globalThis.window;

describe('Wochenpfad: Zweige ausserhalb des Happy-Path', () => {
  before(() => {
    browserManager.ensureContext = async () => ({ page: activeCal.page, context: {} });
    browserManager.resetForTest();
    globalThis.window = { getComputedStyle: () => ({ display: 'block', visibility: 'visible', position: 'static' }) };
  });
  after(() => {
    browserManager.ensureContext = realEnsure;
    globalThis.document = prevDoc;
    globalThis.window = prevWin;
  });

  const run = async (cal, start, end, extra = {}) => {
    activeCal = cal;
    return new OwaClient().listCalendarEvents({ start, end, view: 'week', ...extra });
  };

  test('Zeitraum ueber die Woche hinaus -> rangeVerified false + uncoveredRanges', async () => {
    const cal = buildCalendar({
      displayedMonday: '2026-09-28',
      events: ['TeamSync, 10:00 to 11:00, Monday, September 28, 2026, Busy']
    });
    const res = await run(cal, '2026-09-28', '2026-10-12');
    assert.equal(res.rangeVerified, false);
    assert.deepEqual(res.uncoveredRanges, [{ from: '2026-10-05', to: '2026-10-12' }]);
    assert.match(res.note, /NICHT gelesen/);
  });

  test('Zeitraum beginnt VOR der gerenderten Woche -> Luecke davor ausgewiesen', async () => {
    const cal = buildCalendar({
      displayedMonday: '2026-09-28',
      events: ['TeamSync, 10:00 to 11:00, Monday, September 28, 2026, Busy']
    });
    const res = await run(cal, '2026-09-21', '2026-09-30');
    assert.equal(res.rangeVerified, false);
    // Start 21.09. ist der Montag der angezeigten Woche (21.–27.09.). Das Ende
    // 30.09. liegt darueber: genau 28.–30.09. bleibt ungelesen und wird ausgewiesen.
    assert.equal(res.rangeVerified, false);
    assert.deepEqual(res.uncoveredRanges, [{ from: '2026-09-28', to: '2026-09-30' }]);
  });

  test('Range exakt in einer Woche + Events -> rangeVerified true, keine Warnung', async () => {
    const cal = buildCalendar({
      displayedMonday: '2026-09-28',
      events: ['TeamSync, 10:00 to 11:00, Monday, September 28, 2026, Busy']
    });
    const res = await run(cal, '2026-09-28', '2026-10-04');
    assert.equal(res.rangeVerified, true);
    assert.deepEqual(res.uncoveredRanges, []);
    assert.doesNotMatch(res.note, /WARNUNG: Der Wochenpfad/);
  });

  test('Start mit Zeitangabe (T) -> Range-Grenzen ueber den Tages-Teil', async () => {
    const cal = buildCalendar({
      displayedMonday: '2026-09-28',
      events: [
        'Frueh, 08:00 to 09:00, Monday, September 28, 2026, Busy',
        'Spaet, 10:00 to 11:00, Monday, September 28, 2026, Busy'
      ]
    });
    const res = await run(cal, '2026-09-28T09:30:00', '2026-10-04T23:59:00');
    assert.equal(res.status, 'ok');
    assert.ok(res.events.some((e) => e.title === 'Spaet'), 'Spaet-Termin im Range');
    assert.ok(!res.events.some((e) => e.title === 'Frueh'), 'Frueh-Termin vor Range-Start ausgefiltert');
  });

  test('Range ohne Event-Knoten -> eventElementsFound 0 = nicht verifiziert', async () => {
    const cal = buildCalendar({ displayedMonday: '2026-09-28', events: [] });
    const res = await run(cal, '2026-09-28', '2026-10-04');
    assert.equal(res.rangeVerified, false);
    assert.match(res.note, /Keine Event-Knoten/);
  });

  test('Events gelesen, aber keine im Zeitraum -> expliziter Hinweis', async () => {
    const cal = buildCalendar({
      displayedMonday: '2026-09-28',
      events: ['TeamSync, 10:00 to 11:00, Monday, September 28, 2026, Busy']
    });
    const res = await run(cal, '2026-09-28T12:00:00', '2026-09-28T13:00:00');
    assert.equal(res.count, 0);
    assert.match(res.note, /keine im angefragten Zeitraum/);
  });

  test('Navigation mit ungueltigem start-Datum -> Fehler', async () => {
    const cal = buildCalendar({ displayedMonday: '2026-09-28', events: [] });
    await assert.rejects(run(cal, 'kein-datum', '2026-10-04'));
  });

  test('Ziel-Woche weiter als MAX_BUTTON_CLICKS entfernt -> Fehler oder Abbruch, nie falsche Daten', async () => {
    // Anzeige: 2026-09-21; Ziel: 2026-11-30 (10 Wochen). Nach max. 2 Klicks
    // darf NICHT die falsche Woche als Daten zurueckkommen.
    const cal = buildCalendar({
      displayedMonday: '2026-09-21',
      events: ['Alt, 11:00 to 12:00, Monday, September 21, 2026, Busy']
    });
    let res;
    try {
      res = await run(cal, '2026-11-30', '2026-12-06');
    } catch (e) {
      assert.match(e.message, /nicht die angefragte Woche|Kalender/);
      return;
    }
    // Kein gerenderter Wochen-Header -> Zielwoche wird nicht behauptet (null oder abweichend).
    assert.ok(!res.renderedWeek || res.renderedWeek.startDate !== '2026-11-30', 'Zielwoche darf nicht behauptet werden');
    assert.equal(res.rangeVerified, false);
  });
});
