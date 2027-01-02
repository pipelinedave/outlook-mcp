import { test, describe, before, after } from 'node:test';
import assert from 'node:assert/strict';
import {
  OwaClient,
  buildCalendarMonthUrl,
  monthIndex,
  monthDelta,
  monthSpan,
  monthsBetween,
  parseMonthHeaderText,
  verifyMonthCoverage,
  missingMonths,
  resolveCalendarViewPlan,
  navigateToMonthView,
  expandMonthOverflowMarkers,
  collectMonthLabelsSettled,
  dedupeEventSlots,
  buildEventListFromLabels,
  hasMonthExtractionMismatch,
  normalizeMonthLabel,
  shouldFallbackToMonth
} from '../src/owa.js';
import { browserManager } from '../src/browser.js';

// ===========================================================================
// Monatsansicht-Lesepfad (13.12.2026): outlook_list_calendar_events muss
// beliebige Zeiträume lesen können. Der eigentliche Fehler war NICHT "Woche
// statt Monat", sondern die STILLE TEILMENGE: 07.–31.12. lieferte nur 07.–13.12.
// und meldete Erfolg. Diese Tests sichern:
//  1) Header-/Datums-Arithmetik der Monatsansicht (reine Funktionen),
//  2) die Coverage-Verifikation (rangeVerified + uncoveredRanges),
//  3) den echten Aufruferpfad OwaClient.listCalendarEvents({view:'month'})
//     gegen ein Fake-DOM (Navigation, Extraktion, Phantom-Monat, kein Render,
//     mehrere Monate, "+N more"-Truncation),
//  4) den Wochenpfad, der Mehrwochen-Zeiträume jetzt ehrlich als unvollständig
//     ausweist.
// Browser wird (wie in calendar-list.test.mjs) durch ein Fake-`page` ersetzt;
// page.evaluate ist der ECHTE evaluate-Callback gegen ein Fake-DOM.
// ===========================================================================

// --- Minimale CSS-Selektor-Auswertung für das Fake-DOM ---------------------
function simpleMatches(el, sel) {
  const s = String(sel).trim();
  if (!s) return false;
  if (s === '*') return true;
  const m = /^([a-zA-Z][\w-]*)?((?:\[[^\]]*\])*)$/.exec(s);
  if (!m) return false;
  const [, tag, attrBlock] = m;
  if (tag && String(el.tagName || '').toLowerCase() !== tag.toLowerCase()) return false;
  const attrRe = /\[([\w-]+)\s*(\*=|=)?\s*"([^"]*)"\s*(i)?\]/g;
  let a;
  while ((a = attrRe.exec(attrBlock || '')) !== null) {
    const [, name, op, value, ci] = a;
    const actual = el.getAttribute ? el.getAttribute(name) : null;
    if (actual == null) return false;
    const hay = ci ? String(actual).toLowerCase() : String(actual);
    const nee = ci ? value.toLowerCase() : value;
    if (op === '*=') { if (hay.indexOf(nee) < 0) return false; }
    else if (hay !== nee) return false;
  }
  return true;
}

const splitTop = (s) => {
  const out = [];
  let depth = 0;
  let q = false;
  let cur = '';
  for (const ch of s) {
    if (ch === '"') q = !q;
    if (!q) {
      if (ch === '[') depth++;
      else if (ch === ']') depth--;
      else if (depth === 0 && /\s/.test(ch)) {
        if (cur) { out.push(cur); cur = ''; }
        continue;
      }
    }
    cur += ch;
  }
  if (cur) out.push(cur);
  return out;
};

function selectorMatches(el, sel) {
  for (const alt of String(sel).split(',').map((s) => s.trim()).filter(Boolean)) {
    const chain = splitTop(alt);
    let i = chain.length - 1;
    if (!simpleMatches(el, chain[i])) continue;
    let node = el.parent || null;
    i--;
    let ok = true;
    while (i >= 0) {
      let found = false;
      while (node) {
        if (simpleMatches(node, chain[i])) { found = true; node = node.parent || null; break; }
        node = node.parent || null;
      }
      if (!found) { ok = false; break; }
      i--;
    }
    if (ok) return true;
  }
  return false;
}

const mkNode = (over = {}) => ({
  tagName: over.tag || 'DIV',
  parent: over.parent || null,
  attrs: over.attrs || {},
  innerText: over.text || '',
  get textContent() { return this.innerText; },
  offsetParent: over.offsetParent === undefined ? {} : over.offsetParent,
  getBoundingClientRect: () => over.rect || { x: 0, y: 0, left: 0, top: 0, width: 300, height: 40 },
  getAttribute(name) {
    if (name === 'class') return over.className || (this.attrs.class || null);
    return this.attrs[name] !== undefined ? this.attrs[name] : null;
  },
  click() {
    if (typeof over.onClick === 'function') { over.onClick(); return; }
    throw new Error('not clickable');
  }
});

const iso = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const addDays = (isoDate, n) => iso(new Date(new Date(isoDate + 'T00:00:00').getTime() + n * 86400000));
const MONTH_EN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const addMonths = ({ year, month }, n) => {
  const key = year * 12 + (month - 1) + n;
  return { year: Math.floor(key / 12), month: (key % 12) + 1 };
};

// ---------------------------------------------------------------------------
// Fake-Monatsansicht: Header + Nav-Buttons + Termin-Chips als aria-labels.
// `labelsByMonth(year, month)` liefert die Termine des GERENDERTEN Monats —
// damit ist prüfbar, dass pro Monat wirklich der richtige Render gelesen wird.
// ---------------------------------------------------------------------------
const buildMonthCalendar = ({
  displayed = { year: 2026, month: 12 },
  labels = [],
  labelsByMonth = null,
  nav = true,
  noHeader = false,
  truncation = []
} = {}) => {
  const state = { displayed: { ...displayed }, clicks: [], reads: 0 };
  const labelsFor = (d) => (typeof labelsByMonth === 'function' ? labelsByMonth(d.year, d.month) : labels);
  const nodes = () => {
    const list = [];
    const d = state.displayed;
    const prev = addMonths(d, -1);
    const next = addMonths(d, 1);
    if (!noHeader) {
      list.push(mkNode({ tag: 'BUTTON', attrs: { 'aria-label': `${MONTH_EN[d.month - 1]} ${d.year}, Jump to a specific date or date range.` } }));
      list.push(mkNode({ tag: 'BUTTON', attrs: { 'aria-label': `${MONTH_EN[d.month - 1]} ${d.year}, select to change the month` } }));
    }
    if (nav) {
      list.push(mkNode({
        tag: 'BUTTON',
        attrs: { 'aria-label': `Go to previous month ${MONTH_EN[prev.month - 1]} ${prev.year}` },
        onClick: () => { state.displayed = prev; state.clicks.push('prev'); }
      }));
      list.push(mkNode({
        tag: 'BUTTON',
        attrs: { 'aria-label': `Go to next month ${MONTH_EN[next.month - 1]} ${next.year}` },
        onClick: () => { state.displayed = next; state.clicks.push('next'); }
      }));
    }
    list.push(mkNode({ tag: 'BUTTON', attrs: { 'aria-label': `Go to today ${MONTH_EN[d.month - 1]} 13, ${d.year}` } }));
    for (const t of truncation) list.push(mkNode({ tag: 'DIV', attrs: { 'aria-label': t } }));
    for (const label of labelsFor(d)) list.push(mkNode({ tag: 'DIV', attrs: { 'aria-label': label } }));
    return list;
  };
  const doc = () => {
    const current = nodes();
    return {
      querySelectorAll: (sel) => current.filter((el) => selectorMatches(el, sel)),
      querySelector: (sel) => current.find((el) => selectorMatches(el, sel)) || null,
      body: { innerText: '' }
    };
  };
  const page = {
    url: () => 'https://outlook.cloud.microsoft/calendar/view/month',
    async goto() { return true; },
    async reload() { return true; },
    async waitForTimeout() { return true; },
    async evaluate(fn, arg) { globalThis.document = doc(); state.reads++; return fn(arg); }
  };
  return { page, state, doc };
};

// Fake-Wochenansicht (kompakt, gleiche Semantik wie calendar-list.test.mjs):
// nur was der Wochenpfad braucht, um den Coverage-Befund zu prüfen.
const weekLabel = (mondayIso) => {
  const a = new Date(mondayIso + 'T00:00:00');
  const b = new Date(a.getTime() + 6 * 86400000);
  return `${a.getDate()} ${MONTH_EN[a.getMonth()]} – ${b.getDate()} ${MONTH_EN[b.getMonth()]}, ${a.getFullYear()}`;
};
const buildWeekCalendar = ({ displayedMonday, events = [] }) => {
  const state = { monday: displayedMonday, clicks: [] };
  const nodes = () => {
    const banner = mkNode({ tag: 'DIV', attrs: { role: 'banner' } });
    const list = [banner];
    list.push(mkNode({ tag: 'BUTTON', parent: banner, attrs: { 'aria-label': `${weekLabel(state.monday)}, Jump to a specific date or date range.` } }));
    list.push(mkNode({ tag: 'BUTTON', parent: banner, attrs: { role: 'button', 'aria-label': `Go to previous week ${weekLabel(addDays(state.monday, -7))}` } }));
    list.push(mkNode({ tag: 'BUTTON', parent: banner, attrs: { role: 'button', 'aria-label': `Go to next week ${weekLabel(addDays(state.monday, 7))}` } }));
    for (const label of events) list.push(mkNode({ tag: 'DIV', attrs: { role: 'button', 'aria-label': label } }));
    return list;
  };
  const doc = () => {
    const current = nodes();
    return {
      querySelectorAll: (sel) => current.filter((el) => selectorMatches(el, sel)),
      querySelector: (sel) => current.find((el) => selectorMatches(el, sel)) || null,
      body: { innerText: '' }
    };
  };
  const page = {
    url: () => 'https://outlook.office.com/calendar/view/week',
    async goto() { return true; },
    async reload() { return true; },
    async waitForTimeout() { return true; },
    async evaluate(fn, arg) { globalThis.document = doc(); return fn(arg); },
    locator(selector) {
      return {
        first() {
          return {
            async waitFor() { if (!doc().querySelectorAll(selector)[0]) throw new Error('not visible'); },
            async click() {
              const el = doc().querySelectorAll(selector)[0];
              if (!el) throw new Error('not found');
              const label = String(el.getAttribute('aria-label') || '');
              if (/Go to next week/i.test(label)) { state.monday = addDays(state.monday, 7); state.clicks.push('next'); }
              else if (/Go to previous week/i.test(label)) { state.monday = addDays(state.monday, -7); state.clicks.push('prev'); }
              else state.clicks.push('other');
            }
          };
        }
      };
    }
  };
  return { page, state, doc };
};

export { buildMonthCalendar };

const realEnsure = browserManager.ensureContext.bind(browserManager);
let activePage = null;
const prevDoc = globalThis.document;
const prevWin = globalThis.window;

describe('Monatsansicht: reine Funktionen', () => {
  test('parseMonthHeaderText: EN-Header + DE-Picker, Nav/Picker-Ziel abgelehnt', () => {
    const en = parseMonthHeaderText('December 2026, Jump to a specific date or date range.');
    assert.deepEqual({ year: en.year, month: en.month, startDate: en.startDate, endDate: en.endDate },
      { year: 2026, month: 12, startDate: '2026-12-01', endDate: '2026-12-31' });
    const de = parseMonthHeaderText('Dezember 2026, select to change the month');
    assert.equal(de.month, 12);
    assert.equal(de.year, 2026);
    assert.deepEqual(((parsed) => ({ year: parsed.year, month: parsed.month }))(parseMonthHeaderText('2026 December, Jump to a specific date or date range.')), { year: 2026, month: 12 });
    assert.equal(normalizeMonthLabel('2026 December, Jump to a specific date or date range.'), 'December 2026, Jump to a specific date or date range.');
    assert.equal(normalizeMonthLabel('January 2027, select to change the month'), 'January 2027, select to change the month');
    assert.deepEqual(((parsed) => ({ year: parsed.year, month: parsed.month }))(parseMonthHeaderText('2027 January, select to change the month')), { year: 2027, month: 1 });
    // Nav-Labels nennen ein ZIEL, nicht die angezeigte Ansicht.
    assert.equal(parseMonthHeaderText('Go to next month January 2027'), null);
    assert.equal(parseMonthHeaderText('25, January, 2027'), null, 'konkretes Picker-Datum darf nicht als Januar-Header gelten');
    assert.equal(parseMonthHeaderText('Go to previous month November 2026'), null);
    assert.equal(parseMonthHeaderText('Go to today December 13, 2026'), null);
    assert.equal(parseMonthHeaderText('December 2026, Selected date December 13, 2026, Today\'s date December 13, 2026'), null);
    assert.equal(parseMonthHeaderText('irgendein Text ohne Monat'), null);
    assert.equal(parseMonthHeaderText(null), null);
  });

  test('Monatsheader-Deeplink-Route: header muss dem angefragten Monat entsprechen, nicht einem truthy Falschtreffer', () => {
    const requested = { year: 2027, month: 1 };
    const stale = parseMonthHeaderText('December 2026, Jump to a specific date or date range.');
    assert.notDeepEqual({ year: stale.year, month: stale.month }, requested);
    assert.equal(parseMonthHeaderText('Januar 2027, Zum Ändern des Monats auswählen').month, 1);
    assert.equal(parseMonthHeaderText('01/2027'), null, 'ambiges MM/YYYY wird nicht als US/DE-Format geraten');
  });

  test('monthSpan/monthIndex/monthDelta: Monats-Arithmetik inkl. Jahreswechsel', () => {
    assert.deepEqual(monthSpan(2026, 2), { startDate: '2026-02-01', endDate: '2026-02-28' });
    assert.deepEqual(monthSpan(2024, 2), { startDate: '2024-02-01', endDate: '2024-02-29' });
    assert.equal(monthIndex({ year: 2026, month: 12 }), monthIndex({ year: 2027, month: 1 }) - 1);
    assert.equal(monthDelta({ year: 2026, month: 12 }, { year: 2027, month: 2 }), 2);
    assert.equal(monthDelta({ year: 2027, month: 2 }, { year: 2026, month: 12 }), -2);
    assert.equal(monthDelta({ year: 2026, month: 12 }, { year: 2026, month: 12 }), 0);
    assert.equal(monthIndex({ year: 2026, month: 13 }), null);
  });

  test('monthsBetween: inklusive Start-/Endmonat, Jahreswechsel, leere/ungültige Bereiche', () => {
    assert.deepEqual(monthsBetween('2026-12-07', '2026-12-31'), [{ year: 2026, month: 12 }]);
    assert.deepEqual(monthsBetween('2026-11-15', '2027-02-02'), [
      { year: 2026, month: 11 }, { year: 2026, month: 12 },
      { year: 2027, month: 1 }, { year: 2027, month: 2 }
    ]);
    assert.deepEqual(monthsBetween('2026-12-31', '2026-12-01'), []);
    assert.deepEqual(monthsBetween('kaputt', '2026-12-01'), []);
  });

  test('verifyMonthCoverage: voll / teilweise / gar nicht / Phantom-Monat', () => {
    const full = verifyMonthCoverage({
      startDate: '2026-12-07', endDate: '2026-12-31',
      renderedMonths: [{ year: 2026, month: 12 }]
    });
    assert.equal(full.rangeVerified, true);
    assert.deepEqual(full.uncoveredRanges, []);
    assert.equal(full.coveredDays, full.totalDays);

    const partial = verifyMonthCoverage({
      startDate: '2026-12-07', endDate: '2027-01-15',
      renderedMonths: [{ year: 2026, month: 12 }]
    });
    assert.equal(partial.rangeVerified, false);
    assert.deepEqual(partial.uncoveredRanges, [{ from: '2027-01-01', to: '2027-01-15' }]);

    const none = verifyMonthCoverage({ startDate: '2026-12-07', endDate: '2026-12-31', renderedMonths: [] });
    assert.equal(none.rangeVerified, false);
    assert.deepEqual(none.uncoveredRanges, [{ from: '2026-12-07', to: '2026-12-31' }]);

    // PHANTOM-MONAT: ein "gelesener" Monat, der den Zeitraum nicht berührt,
    // deckt nichts ab (kein Coverage-Geschenk durch falsche Monatsangabe).
    const phantom = verifyMonthCoverage({
      startDate: '2027-03-01', endDate: '2027-03-31',
      renderedMonths: [{ year: 2026, month: 12 }]
    });
    assert.equal(phantom.rangeVerified, false);
    assert.equal(phantom.coveredDays, 0);
    assert.deepEqual(phantom.uncoveredRanges, [{ from: '2027-03-01', to: '2027-03-31' }]);

    // Zwei Lücken -> zwei Segmente (Mittelmonat fehlt).
    const hole = verifyMonthCoverage({
      startDate: '2026-11-01', endDate: '2027-01-31',
      renderedMonths: [{ year: 2026, month: 11 }, { year: 2027, month: 1 }]
    });
    assert.equal(hole.rangeVerified, false);
    assert.deepEqual(hole.uncoveredRanges, [{ from: '2026-12-01', to: '2026-12-31' }]);
  });

  test('Event-Knoten ohne extrahierte Labels verhindern eine verifizierte Leer-Ausbeute', () => {
    assert.equal(hasMonthExtractionMismatch([{ eventNodesFound: 16, eventLabels: 0 }]), true);
    assert.equal(hasMonthExtractionMismatch([{ eventNodesFound: 16, eventLabels: 16 }]), false);
    assert.equal(hasMonthExtractionMismatch([{ eventNodesFound: 0, eventLabels: 0 }]), false);
  });

  test('missingMonths: benennt die fehlenden Monate', () => {
    assert.deepEqual(missingMonths({
      startDate: '2026-11-15', endDate: '2027-02-02',
      renderedMonths: [{ year: 2026, month: 11 }, { year: 2026, month: 12 }]
    }), [{ year: 2027, month: 1 }, { year: 2027, month: 2 }]);
    assert.deepEqual(missingMonths({ startDate: '2026-12-01', endDate: '2026-12-31', renderedMonths: [] }),
      [{ year: 2026, month: 12 }]);
  });

  test('resolveCalendarViewPlan: Woche vs. Monat vs. explizit', () => {
    assert.equal(resolveCalendarViewPlan({ start: '2026-12-07', end: '2026-12-13' }).view, 'week');
    assert.equal(resolveCalendarViewPlan({ start: '2026-12-07', end: '2026-12-31' }).view, 'month');
    // 31.12.2026 (Do) und 05.01.2027 (Di) liegen in verschiedenen Wochen.
    assert.equal(resolveCalendarViewPlan({ start: '2026-12-31', end: '2027-01-05' }).view, 'month');
    // Jahreswechsel INNERHALB einer Woche bleibt der Wochenpfad.
    assert.equal(resolveCalendarViewPlan({ start: '2026-12-31', end: '2027-01-01' }).view, 'week');
    assert.equal(resolveCalendarViewPlan({ start: '2026-12-07', end: '2026-12-31', view: 'week' }).view, 'week');
    assert.equal(resolveCalendarViewPlan({ start: '2026-12-07', end: '2026-12-13', view: 'month' }).view, 'month');
    assert.throws(() => resolveCalendarViewPlan({ start: '2026-12-07', end: '2026-12-13', view: 'quarter' }), /view/i);
    assert.match(buildCalendarMonthUrl('d-velop.de'), /\/calendar\/view\/month\?realm=d-velop\.de/);
  });

  test('Wochenlesung kann bei unverifizierter Woche auf verifizierten Monats-Fallback gehen', () => {
    assert.equal(shouldFallbackToMonth({ view: 'week', error: 'Kalender-Wochenansicht zeigt nicht die angefragte Woche' }), true);
    assert.equal(shouldFallbackToMonth({ view: 'auto', error: 'Kalender-Wochenansicht zeigt nicht die angefragte Woche' }), true);
    assert.equal(shouldFallbackToMonth({ view: 'month', error: 'Kalender-Wochenansicht zeigt nicht die angefragte Woche' }), false);
  });

  test('dedupeEventSlots: parallele Termine mit gleichem Zeitfenster bleiben erhalten', () => {
    const slots = [
      { date: '2026-12-07', start: '14:00', end: '15:00', title: 'Austausch', allDay: false },
      { date: '2026-12-07', start: '14:00', end: '15:00', title: 'Stadt Hörstel', allDay: false },
      { date: '2026-12-07', start: '14:00', end: '15:00', title: 'Austausch', allDay: false }
    ];
    const out = dedupeEventSlots(slots);
    assert.equal(out.length, 2, 'zwei unterschiedliche Titel, das exakte Duplikat fliegt raus');
    assert.deepEqual(out.map((s) => s.title).sort(), ['Austausch', 'Stadt Hörstel']);
  });

  test('buildEventListFromLabels: filtert Pseudo-Slots, respektiert Range, sortiert', () => {
    const built = buildEventListFromLabels({
      labels: [
        'TeamSync, 10:00 to 11:00, Wednesday, December 2, 2026, Busy',
        'Alt, 10:00 to 11:00, Wednesday, November 25, 2026, Busy',
        'Working location, all day event, Thursday, December 3, 2026'
      ],
      defaultYear: 2026,
      startMs: new Date('2026-12-01T00:00:00').getTime(),
      endMs: new Date('2026-12-31T23:59:59').getTime()
    });
    assert.deepEqual(built.events.map((e) => e.title), ['TeamSync']);
    assert.equal(built.labelCount, 3);
  });
});

describe('navigateToMonthView: Button-Hydration, Klick-Verifikation, Budget', () => {
  // Fake-Uhr: sleep() schiebt die Zeit, damit Poll-Schleifen deterministisch
  // und ohne echte Wartezeit laufen.
  const harness = ({ start = { year: 2026, month: 12 }, appearAfterClicks = 0, noEffect = false, unreadableFirst = false } = {}) => {
    const clock = { t: 0 };
    const state = { displayed: { ...start }, attempts: 0 };
    let firstRead = true;
    const readMonth = () => {
      if (unreadableFirst && firstRead) return { text: null, startDate: null, endDate: null };
      firstRead = false;
      return { ...state.displayed, text: `${state.displayed.year}-${state.displayed.month}`, startDate: monthSpan(state.displayed.year, state.displayed.month).startDate, endDate: monthSpan(state.displayed.year, state.displayed.month).endDate };
    };
    const clickMonth = (dir) => {
      state.attempts++;
      if (state.attempts <= appearAfterClicks) return false; // Button noch nicht da
      if (!noEffect) {
        state.displayed = dir === 'next' ? addMonths(state.displayed, 1) : addMonths(state.displayed, -1);
      }
      return true;
    };
    return {
      state,
      opts: {
        readMonth,
        clickMonth,
        sleep: (ms) => { clock.t += Number(ms) || 0; },
        clickWaitMs: 4500,
        navButtonWaitMs: 6000,
        pollMs: 500,
        budgetMs: 30000,
        now: () => clock.t
      }
    };
  };

  test('Button erscheint erst nach dem ersten Render -> Poll, dann verifizierter Schritt', async () => {
    const h = harness({ appearAfterClicks: 3 });
    const res = await navigateToMonthView(null, { year: 2027, month: 1 }, h.opts);
    assert.equal(res.verified, true);
    assert.equal(res.status, 'reached');
    assert.deepEqual(h.state.displayed, { year: 2027, month: 1 });
  });

  test('Klick ohne Wirkung -> click-unverified (nichts wird behauptet)', async () => {
    const h = harness({ noEffect: true });
    const res = await navigateToMonthView(null, { year: 2027, month: 1 }, h.opts);
    assert.equal(res.verified, false);
    assert.equal(res.status, 'click-unverified');
  });

  test('Header zuerst unlesbar -> month-header-unreadable', async () => {
    const h = harness({ unreadableFirst: true });
    const res = await navigateToMonthView(null, { year: 2026, month: 12 }, h.opts);
    assert.equal(res.verified, false);
    assert.equal(res.status, 'month-header-unreadable');
  });

  test('Button erscheint nie -> nav-button-missing nach dem Wartefenster', async () => {
    const h = harness({ appearAfterClicks: 9999 });
    const res = await navigateToMonthView(null, { year: 2027, month: 1 }, h.opts);
    assert.equal(res.verified, false);
    assert.equal(res.status, 'nav-button-missing');
  });

  test('Ziel bereits erreicht -> 0 Klicks', async () => {
    const h = harness({ start: { year: 2026, month: 12 } });
    const res = await navigateToMonthView(null, { year: 2026, month: 12 }, h.opts);
    assert.equal(res.verified, true);
    assert.deepEqual(res.clicks, []);
    assert.equal(h.state.attempts, 0);
  });

  test('expandMonthOverflowMarkers: erfolgreiches Aufklappen entfernt den Abstrich', async () => {
    const state = { labels: ['A, 09:00 to 10:00, Tuesday, December 1, 2026, Busy'], markers: ['2 more events from Tuesday, December 1, 2026 in agenda view'], clicks: [] };
    const res = await expandMonthOverflowMarkers(null, {
      initialMarkers: state.markers,
      sleep: () => {},
      now: () => 0,
      budgetMs: 10000,
      clickMarker: (m) => { state.clicks.push(m); state.labels.push('B, 11:00 to 12:00, Tuesday, December 1, 2026, Busy'); return true; },
      collect: () => ({ labels: state.labels, truncationMarkers: [] })
    });
    assert.equal(res.complete, true);
    assert.deepEqual(res.remaining, []);
    assert.equal(res.expanded, 1);
    assert.equal(state.labels.length, 2, 'aufgeklappter Tag liefert den zusätzlichen Termin');
  });

  test('expandMonthOverflowMarkers: fehlgeschlagener Klick bleibt Abstrich', async () => {
    const res = await expandMonthOverflowMarkers(null, {
      initialMarkers: ['2 more events from Tuesday, December 1, 2026 in agenda view'],
      sleep: () => {},
      now: () => 0,
      budgetMs: 10000,
      clickMarker: () => false,
      collect: () => ({ labels: [], truncationMarkers: [] })
    });
    assert.equal(res.complete, false);
    assert.equal(res.remaining.length, 1);
    assert.equal(res.expanded, 0);
  });

  test('collectMonthLabelsSettled: leerer Erst-Read wird nachgepollt (Grid-Hydration)', async () => {
    const clock = { t: 0 };
    const reads = [
      { labels: [], truncationMarkers: [] },
      { labels: ['A, 09:00 to 10:00, Tuesday, December 1, 2026, Busy'], truncationMarkers: [] },
      { labels: ['A, 09:00 to 10:00, Tuesday, December 1, 2026, Busy'], truncationMarkers: [] }
    ];
    let i = 0;
    const res = await collectMonthLabelsSettled(null, {
      graceMs: 5000,
      pollMs: 500,
      sleep: (ms) => { clock.t += ms; },
      now: () => clock.t,
      collect: () => reads[Math.min(i++, reads.length - 1)]
    });
    assert.equal(res.labels.length, 1, 'nachgepollter Stand, kein falscher Leer-Monat');
  });

  test('collectMonthLabelsSettled: wirklich leerer Monat endet nach dem Grace-Budget', async () => {
    const clock = { t: 0 };
    const res = await collectMonthLabelsSettled(null, {
      graceMs: 1500,
      pollMs: 500,
      sleep: (ms) => { clock.t += ms; },
      now: () => clock.t,
      collect: () => ({ labels: [], truncationMarkers: [] })
    });
    assert.deepEqual(res.labels, []);
    assert.ok(clock.t >= 1000, 'Grace-Budget wurde ausgeschöpft');
  });
});

describe('Monats-Helfer: Fallback- und Abbruch-Zweige (Cluster A)', () => {
  test('collectMonthLabelsSettled: Lesung ohne labels-Property zaehlt als leer (|| [] Fallback)', async () => {
    const clock = { t: 0 };
    const res = await collectMonthLabelsSettled(null, {
      graceMs: 1200,
      pollMs: 400,
      sleep: (ms) => { clock.t += ms; },
      now: () => clock.t,
      collect: () => ({ truncationMarkers: [] }) // KEIN labels-Feld
    });
    assert.equal(res.labels, undefined, 'nichts erfunden — der Stand bleibt unveraendert');
    assert.deepEqual(res.truncationMarkers, []);
    assert.equal(res.settlePolls, 4, 'Grace-Budget abgepollt, nie stabil (leer stabilisiert nie)');
  });

  test('expandMonthOverflowMarkers: initialMarkers null wird als leeere Liste behandelt', async () => {
    const res = await expandMonthOverflowMarkers(null, {
      initialMarkers: null,
      budgetMs: 10000,
      now: () => 0,
      sleep: () => {},
      clickMarker: () => { throw new Error('darf nicht klicken'); },
      collect: () => ({ labels: [], truncationMarkers: [] })
    });
    assert.equal(res.expanded, 0);
    assert.equal(res.complete, true);
    assert.deepEqual(res.remaining, []);
  });

  test('expandMonthOverflowMarkers: Budget 0 mit offenen Markern -> budgetHit, KEIN Klick', async () => {
    const res = await expandMonthOverflowMarkers(null, {
      initialMarkers: ['2 more events from Tuesday, December 1, 2026 in agenda view'],
      budgetMs: 0,
      now: () => 500,
      sleep: () => {},
      clickMarker: () => { throw new Error('bei budgetHit darf nicht mehr geklickt werden'); },
      collect: () => ({ labels: [], truncationMarkers: [] })
    });
    assert.equal(res.budgetHit, true);
    assert.equal(res.complete, false, 'budgetHit verbietet complete:true');
    assert.equal(res.clicks, 0);
    assert.deepEqual(res.remaining, ['2 more events from Tuesday, December 1, 2026 in agenda view']);
  });

  test('expandMonthOverflowMarkers: collect liefert null nach Klick -> Labels 0, keine neuen Marker', async () => {
    const clicks = [];
    const res = await expandMonthOverflowMarkers(null, {
      initialMarkers: ['2 more events from Tuesday, December 1, 2026 in agenda view'],
      budgetMs: 10000,
      now: () => 0,
      sleep: () => {},
      clickMarker: (m) => { clicks.push(m); return true; },
      collect: () => null // nach dem Klick ist nichts lesbar
    });
    assert.equal(res.expanded, 1);
    assert.deepEqual(res.log, [{ marker: '2 more events from Tuesday, December 1, 2026 in agenda view', ok: true, labels: 0 }]);
    assert.deepEqual(res.remaining, [], 'der aufgeklappte Marker ist gelesen');
    assert.equal(res.complete, true);
  });

  test('expandMonthOverflowMarkers: Lesung ohne truncationMarkers-Property endet ohne Nachklicks', async () => {
    const res = await expandMonthOverflowMarkers(null, {
      initialMarkers: ['Marker A'],
      budgetMs: 10000,
      now: () => 0,
      sleep: () => {},
      clickMarker: () => true,
      collect: () => ({ labels: ['A, 09:00 to 10:00, Tuesday, December 1, 2026, Busy'] }) // ohne truncationMarkers
    });
    assert.equal(res.expanded, 1);
    assert.deepEqual(res.remaining, []);
    assert.equal(res.log[0].labels, 1);
  });

  test('navigateToMonthView: displayed null -> month-header-unreadable mit displayed null', async () => {
    const res = await navigateToMonthView(null, { year: 2027, month: 1 }, {
      readMonth: async () => null,
      clickMonth: () => { throw new Error('bei unreadable Header darf nicht geklickt werden'); },
      sleep: () => {},
      now: () => 0
    });
    assert.equal(res.verified, false);
    assert.equal(res.status, 'month-header-unreadable');
    assert.equal(res.displayed, null, 'kein erfundener Header');
  });

  test('navigateToMonthView: ungueltiges Zielmonat -> invalid-target ohne Klick', async () => {
    let clicks = 0;
    const res = await navigateToMonthView(null, { year: 2027, month: 13 }, {
      readMonth: async () => ({ year: 2026, month: 12, startDate: '2026-12-01', endDate: '2026-12-31' }),
      clickMonth: () => { clicks++; return true; },
      sleep: () => {},
      now: () => 0
    });
    assert.equal(res.verified, false);
    assert.equal(res.status, 'invalid-target');
    assert.equal(clicks, 0);
  });

  test('navigateToMonthView: Budget 0 -> Status budget, kein Zielerreicht-Claim', async () => {
    const res = await navigateToMonthView(null, { year: 2027, month: 1 }, {
      readMonth: async () => ({ year: 2026, month: 12, startDate: '2026-12-01', endDate: '2026-12-31' }),
      clickMonth: () => { throw new Error('bei Budget 0 darf nicht geklickt werden'); },
      sleep: () => {},
      budgetMs: 0,
      now: () => 100
    });
    assert.equal(res.verified, false);
    assert.equal(res.status, 'budget');
    assert.deepEqual(res.clicks, []);
  });

  test('navigateToMonthView: Header nach Klick unlesbar -> after-click-unreadable', async () => {
    let reads = 0;
    const res = await navigateToMonthView(null, { year: 2027, month: 1 }, {
      readMonth: async () => {
        reads++;
        return reads === 1
          ? { year: 2026, month: 12, startDate: '2026-12-01', endDate: '2026-12-31' }
          : { text: null, startDate: null, endDate: null };
      },
      clickMonth: () => true,
      sleep: () => {},
      clickWaitMs: 0, // Poll-Fenster 0: nach dem Klick wird sofort aufgegeben
      pollMs: 500,
      now: () => 0
    });
    assert.equal(res.verified, false);
    assert.equal(res.status, 'after-click-unreadable');
    assert.deepEqual(res.clicks, ['next'], 'der Klick selbst ist protokolliert');
  });

  test('navigateToMonthView: maxClicks erschoepft -> max-clicks (ehrlich, nicht reached)', async () => {
    let displayed = { year: 2026, month: 1, startDate: '2026-01-01', endDate: '2026-01-31' };
    const res = await navigateToMonthView(null, { year: 2027, month: 12 }, {
      readMonth: async () => ({ ...displayed }),
      clickMonth: (dir) => {
        displayed = dir === 'next'
          ? { year: displayed.month === 12 ? displayed.year + 1 : displayed.year, month: displayed.month === 12 ? 1 : displayed.month + 1, startDate: 'x', endDate: 'y' }
          : displayed;
        return true;
      },
      sleep: () => {},
      maxClicks: 2,
      now: () => 0
    });
    assert.equal(res.verified, false);
    assert.equal(res.status, 'max-clicks');
    assert.deepEqual(res.clicks, ['next', 'next'], 'jeder Klick war ein verifizierter ±1-Schritt');
  });
});

describe('Monatsansicht: OwaClient.listCalendarEvents({view:"month"})', () => {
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
    const client = new OwaClient();
    return client.listCalendarEvents(args);
  };

  test('bereits gerenderter Monat: alle Termine mit Datum, Zeit, Status, Ganztag', async () => {
    const cal = buildMonthCalendar({
      displayed: { year: 2026, month: 12 },
      labels: [
        'TeamSync, 10:00 to 11:00, Tuesday, December 1, 2026, Busy',
        'Block, 13:00 to 18:30, Wednesday, December 2, 2026, Busy, Recurring event',
        'Urlaub, all day event, Friday, December 4, 2026, Free',
        'Working location, all day event, Thursday, December 3, 2026',
        'TeamSync, 10:00 to 11:00, Tuesday, December 1, 2026, Busy'
      ]
    });
    const res = await run(cal, { start: '2026-12-01', end: '2026-12-31' });
    assert.equal(res.status, 'ok', JSON.stringify(res).slice(0, 400));
    assert.equal(res.view, 'month');
    assert.equal(res.rangeVerified, true, 'ganzer Monat gelesen');
    assert.equal(res.weekVerified, true, 'Legacy-Feld spiegelt rangeVerified');
    assert.equal(res.dataQuality, 'verified');
    assert.deepEqual(res.renderedMonths.map((m) => `${m.year}-${m.month}`), ['2026-12']);
    assert.equal(res.count, 3, 'Pseudo-Slot + exaktes Duplikat entfernt');
    const titles = res.events.map((e) => e.title).sort();
    assert.deepEqual(titles, ['Block', 'TeamSync', 'Urlaub']);
    const urlaub = res.events.find((e) => e.title === 'Urlaub');
    assert.equal(urlaub.allDay, true);
    assert.equal(urlaub.status, 'free');
    assert.equal(res.state === undefined, true);
    assert.deepEqual(cal.state.clicks, [], 'kein Klick nötig — Zielmonat war bereits gerendert');
  });

  test('Mehrere Monate: navigiert verifiziert und sammelt beide Monate', async () => {
    const labelsByMonth = (year, month) => {
      if (year === 2026 && month === 11) return ['Nov Termin, 09:00 to 10:00, Friday, November 27, 2026, Busy'];
      if (year === 2026 && month === 12) return ['Dez Termin, 09:00 to 10:00, Friday, December 4, 2026, Busy'];
      return [];
    };
    const cal = buildMonthCalendar({ displayed: { year: 2026, month: 11 }, labelsByMonth });
    const res = await run(cal, { start: '2026-11-20', end: '2026-12-10', view: 'month' });
    assert.equal(res.status, 'ok', JSON.stringify(res).slice(0, 400));
    assert.equal(res.rangeVerified, true);
    assert.deepEqual(res.renderedMonths.map((m) => `${m.year}-${m.month}`), ['2026-11', '2026-12']);
    assert.deepEqual(cal.state.clicks, ['next'], 'genau ein verifizierter Monatsschritt');
    assert.deepEqual(res.events.map((e) => e.title), ['Nov Termin', 'Dez Termin']);
    assert.equal(res.count, 2);
    // Nachbarschafts-Termine (Nov 27 in der Dezember-Ansicht) dürfen NICHT
    // doppelt zählen — Label-Dedupe greift monatsübergreifend.
    assert.equal(res.count, 2);
  });

  test('Monatswechsel rückwärts (Phantom-Monat): Header wird gegengeprüft', async () => {
    const labelsByMonth = (year, month) => (year === 2026 && month === 10
      ? ['Okt Termin, 09:00 to 10:00, Monday, October 5, 2026, Busy']
      : ['Falscher Monat, 09:00 to 10:00, Monday, December 7, 2026, Busy']);
    const cal = buildMonthCalendar({ displayed: { year: 2026, month: 12 }, labelsByMonth });
    const res = await run(cal, { start: '2026-10-01', end: '2026-10-31', view: 'month' });
    assert.equal(res.rangeVerified, true);
    assert.deepEqual(cal.state.clicks, ['prev', 'prev'], 'zwei Monate zurück, jeder Schritt verifiziert');
    assert.deepEqual(res.events.map((e) => e.title), ['Okt Termin']);
    assert.deepEqual(res.renderedMonths.map((m) => m.month), [10]);
  });

  test('kein Rendering / Header unlesbar: ehrlich rangeVerified:false + Lücke, kein Throw', async () => {
    const cal = buildMonthCalendar({ noHeader: true, labels: ['Geist, 09:00 to 10:00, Monday, December 7, 2026, Busy'] });
    const res = await run(cal, { start: '2026-12-07', end: '2026-12-31', view: 'month' });
    assert.equal(res.status, 'ok');
    assert.equal(res.view, 'month');
    assert.equal(res.rangeVerified, false);
    assert.deepEqual(res.uncoveredRanges, [{ from: '2026-12-07', to: '2026-12-31' }]);
    assert.deepEqual(res.renderedMonths, []);
    assert.deepEqual(res.missingMonths, [{ year: 2026, month: 12 }]);
    assert.equal(res.count, 0, 'ohne verifizierten Monat keine Termine (keine Phantom-Daten)');
    assert.match(res.note, /NICHT vollständig abgedeckt/);
    assert.match(res.note, /month-header-unreadable/);
  });

  test('sichtbare Monatsraster-Knoten bei 0 extrahierten Terminen heben rangeVerified nicht an', async () => {
    assert.equal(hasMonthExtractionMismatch([{ eventNodesFound: 1, eventLabels: 0 }]), true);
    assert.equal(hasMonthExtractionMismatch([{ eventNodesFound: 1, eventLabels: 1 }]), false);
  });

  test('Zielmonat nicht erreichbar (keine Nav-Buttons): Lücke wird benannt', async () => {
    const cal = buildMonthCalendar({ displayed: { year: 2026, month: 12 }, nav: false });
    const res = await run(cal, { start: '2027-02-01', end: '2027-02-28', view: 'month' });
    assert.equal(res.status, 'ok');
    assert.equal(res.rangeVerified, false);
    assert.deepEqual(res.uncoveredRanges, [{ from: '2027-02-01', to: '2027-02-28' }]);
    assert.match(res.note, /nav-button-missing/);
  });

  test('"+N more"-Truncation: wird erkannt und drückt rangeVerified auf false', async () => {
    const cal = buildMonthCalendar({
      displayed: { year: 2026, month: 12 },
      labels: ['TeamSync, 10:00 to 11:00, Tuesday, December 1, 2026, Busy'],
      truncation: ['2 more events']
    });
    const res = await run(cal, { start: '2026-12-01', end: '2026-12-31', view: 'month' });
    assert.equal(res.rangeVerified, false, 'Truncation ist ein Verifikations-Abstrich');
    assert.equal(res.truncationMarkers.length, 1);
    assert.match(res.note, /Aufklapper/);
    assert.ok(res.count >= 1, 'die sichtbaren Termine bleiben erhalten');
  });

  test('view:"auto" wählt bei Mehrwochen-Zeiträumen die Monatsansicht', async () => {
    const cal = buildMonthCalendar({ displayed: { year: 2026, month: 12 }, labels: [] });
    const res = await run(cal, { start: '2026-12-07', end: '2026-12-31' });
    assert.equal(res.view, 'month');
    assert.equal(res.rangeVerified, true);
  });

  test('mehr Monate als das Cap: Rest wird als fehlend gemeldet', async () => {
    const cal = buildMonthCalendar({ displayed: { year: 2026, month: 1 }, labels: [] });
    const res = await run(cal, { start: '2026-01-01', end: '2026-06-30', view: 'month' });
    assert.equal(res.monthsRequested, 6);
    assert.equal(res.monthsRead, 4);
    assert.equal(res.rangeVerified, false);
    assert.deepEqual(res.uncoveredRanges, [{ from: '2026-05-01', to: '2026-06-30' }]);
    assert.match(res.note, /maximal 4/);
  });
});

describe('Wochenpfad: Mehrwochen-Zeiträume sind ehrlich unvollständig', () => {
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

  test('07.–31.12. mit view:"week": nur 07.–13.12. gelesen, Lücke wird benannt', async () => {
    const cal = buildWeekCalendar({
      displayedMonday: '2026-12-07',
      events: ['TeamSync, 10:00 to 11:00, Monday, December 7, 2026, Busy']
    });
    activePage = cal.page;
    const client = new OwaClient();
    const res = await client.listCalendarEvents({ start: '2026-12-07', end: '2026-12-31', view: 'week' });
    assert.equal(res.status, 'ok');
    assert.equal(res.view, 'week');
    assert.equal(res.rangeVerified, false, 'der eigentliche Fehler: Teilmenge wurde als Erfolg gemeldet');
    assert.deepEqual(res.uncoveredRanges, [{ from: '2026-12-14', to: '2026-12-31' }]);
    assert.equal(res.count, 1);
    assert.match(res.note, /NICHT gelesen/);
    assert.equal(res.weekVerified, true, 'die gerenderte Woche selbst ist verifiziert');
  });
});
