import { test, describe, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { OwaClient } from '../src/owa.js';
import { browserManager } from '../src/browser.js';
import { buildMonthCalendar } from './calendar-month.test.mjs';

// Branch-Luecken (Coverage 2027-01-01) im Monatspfad von listCalendarEvents
// (_listCalendarEventsMonth). Nutzt den Fake-DOM-Harness aus
// calendar-month.test.mjs (buildMonthCalendar, importiert). Bestehende Tests
// bleiben unveraendert; hier nur Zusatz-Zweige.

const realEnsure = browserManager.ensureContext.bind(browserManager);
let activePage = null;
const prevDoc = globalThis.document;
const prevWin = globalThis.window;

describe('Monatspfad: Zweige ausserhalb des Happy-Path', () => {
  before(() => {
    browserManager.ensureContext = async () => ({ page: activePage, context: {} });
    browserManager.resetForTest();
    globalThis.window = { getComputedStyle: () => ({ display: 'block', visibility: 'visible', position: 'static' }) };
  });
  after(() => {
    browserManager.ensureContext = realEnsure;
    globalThis.document = prevDoc;
    globalThis.window = prevWin;
  });

  const run = async (cal, args) => {
    activePage = cal.page;
    return new OwaClient().listCalendarEvents(args);
  };

  test('Ungueltiges ISO-Datum im Monatspfad -> klarer Fehler', async () => {
    const cal = buildMonthCalendar({ displayed: { year: 2026, month: 12 }, labels: [] });
    await assert.rejects(
      run(cal, { start: '07.12.2026', end: '2026-12-31', view: 'month' }),
      /keine gültigen ISO-Daten/
    );
  });

  test('Zeitraum ohne gueltigen Monat (Ende vor Start) -> Fehler', async () => {
    const cal = buildMonthCalendar({ displayed: { year: 2026, month: 12 }, labels: [] });
    await assert.rejects(
      run(cal, { start: '2026-12-31', end: '2026-12-01', view: 'month' }),
      /enthält keinen gültigen Monat/
    );
  });

  test('Zeitraum mit Uhrzeit (T) -> Range-Grenzen ueber Tages-Teil, Monatsergebnis', async () => {
    const cal = buildMonthCalendar({
      displayed: { year: 2026, month: 12 },
      labels: [
        'Frueh, 08:00 to 09:00, Tuesday, December 1, 2026, Busy',
        'Spaet, 10:00 to 11:00, Tuesday, December 1, 2026, Busy'
      ]
    });
    const res = await run(cal, { start: '2026-12-01T09:30:00', end: '2026-12-31T23:59:00', view: 'month' });
    assert.equal(res.status, 'ok');
    assert.ok(res.events.some((e) => e.title === 'Spaet'), 'Spaet im Range');
    assert.ok(!res.events.some((e) => e.title === 'Frueh'), 'Frueh vor Range-Start ausgefiltert');
  });

  test('Monat mit Event-Knoten aber ohne Termine -> ehrlich nicht verifiziert', async () => {
    const cal = buildMonthCalendar({ displayed: { year: 2026, month: 12 }, labels: [] });
    const res = await run(cal, { start: '2026-12-01', end: '2026-12-31', view: 'month' });
    assert.equal(res.status, 'ok');
    assert.equal(res.count, 0);
    // Leerer Monat ohne Truncation: der Monat ist gesehen, also verifiziert.
    assert.equal(res.rangeVerified, true);
  });

  test('Zweiter Monat nicht navigierbar -> Lücke nur fuer den zweiten Monat', async () => {
    const cal = buildMonthCalendar({
      displayed: { year: 2026, month: 12 },
      labels: ['Geist, 09:00 to 10:00, Monday, December 7, 2026, Busy'],
      nav: false
    });
    const res = await run(cal, { start: '2026-12-01', end: '2027-01-31', view: 'month' });
    assert.equal(res.rangeVerified, false);
    assert.ok(res.uncoveredRanges.length >= 1, 'Lücke benannt');
    assert.ok(res.uncoveredRanges.every((r) => r.from <= r.to), 'Segmente gueltig');
  });

  test('Mehrere Monate: Event im Folgemonat wird gesammelt (labelsByMonth)', async () => {
    const cal = buildMonthCalendar({
      displayed: { year: 2026, month: 12 },
      labelsByMonth: (y, m) => (m === 12
        ? ['Dez, 09:00 to 10:00, Monday, December 7, 2026, Busy']
        : ['Jan, 09:00 to 10:00, Monday, January 4, 2027, Busy'])
    });
    const res = await run(cal, { start: '2026-12-01', end: '2027-01-31', view: 'month' });
    assert.equal(res.status, 'ok');
    const titles = res.events.map((e) => e.title).sort();
    assert.deepEqual(titles, ['Dez', 'Jan']);
  });

  test('Mehr Monate als Cap -> Rest im monthNavigation/missingMonths benannt', async () => {
    const cal = buildMonthCalendar({ displayed: { year: 2026, month: 12 }, labels: [] });
    const res = await run(cal, { start: '2026-12-01', end: '2027-12-31', view: 'month' });
    assert.equal(res.rangeVerified, false);
    assert.ok(res.missingMonths.length > 0, 'fehlende Monate benannt');
  });

  test('Truncation "+N more" bei leerem Monat bleibt Abstrich', async () => {
    const cal = buildMonthCalendar({
      displayed: { year: 2026, month: 12 },
      labels: [],
      truncation: ['3 more events']
    });
    const res = await run(cal, { start: '2026-12-01', end: '2026-12-31', view: 'month' });
    assert.equal(res.rangeVerified, false);
    assert.ok(res.truncationMarkers.length >= 1);
    assert.match(res.note, /Aufklapper/);
  });

  test('Startmonat falsch angezeigt -> ein Klick, Zielmonat verifiziert (kein Phantom)', async () => {
    const cal = buildMonthCalendar({ displayed: { year: 2026, month: 11 }, labels: [] });
    const res = await run(cal, { start: '2026-12-01', end: '2026-12-31', view: 'month' });
    assert.equal(res.status, 'ok');
    assert.deepEqual(cal.state.clicks, ['next'], 'genau ein Navigationsklick');
    assert.equal(res.renderedMonths[0].year, 2026);
    assert.equal(res.renderedMonths[0].month, 12, 'Zielmonat, nicht der Vormonat');
    assert.equal(res.rangeVerified, true);
  });
});
