import { test, describe, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { OwaClient } from '../src/owa.js';
import { browserManager } from '../src/browser.js';

// ===========================================================================
// ECHTER AUFRUFENDER PFAD: OwaClient.getFreeBusy().
//
// Bisher testete jede Datei die ENTSCHEIDUNGSFUNKTIONEN. Das ist genau die
// Fehlerklasse, die in Lauf 5 zugeschlagen hat: resolveDataQuality und
// isBelievableBusySlots waren "korrekt", verdrahtet war die alte
// Ein-Zeilen-Form. Diese Datei ruft die echte Methode auf und prueft das
// ERGEBNIS-OBJEKT, das der MCP-Client sieht.
//
// Der Browser wird durch einen Fake-`page` ersetzt (browserManager.ensureContext
// ist patchbar, weil browserManager eine mutierbare Instanz ist). page.evaluate
// ist der ECHTE evaluate-Callback gegen ein Fake-DOM — dieselbe Komposition
// wie in Produktion, nur ohne Chromium.
//
// Das Fake modelliert das, was Lauf 5 belegt hat:
//   - der Wochen-Header traegt die ANGEZEIGTE Woche (nicht das Klickziel),
//   - "Go to next/previous week" aendert die angezeigte Woche beim Klick,
//   - der harte Reload der startdate-URL aendert die View NICHT (belegt:
//     urlAfterNavigation korrekt, View unveraendert).
// ===========================================================================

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

// Whitespace-Zerlegung NUR ausserhalb von Klammern/Quotes: die Produktions-
// Selektoren enthalten Leerzeichen im Attributwert ("[aria-label*="Next week" i]").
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
  }
});

const iso = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const addDays = (isoDate, n) => iso(new Date(new Date(isoDate + 'T00:00:00').getTime() + n * 86400000));
const MONTH_EN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

// Die OWA-Form des angezeigten Headers (Live-Beleg 26.09.2026). WICHTIG: der
// Monat gehoert zu SEINEM Tag — eine Woche 28.09.–04.10. lautet
// "28 September – 4 October, 2026", nicht "28–4 September".
const weekLabel = (mondayIso) => {
  const a = new Date(mondayIso + 'T00:00:00');
  const b = new Date(a.getTime() + 6 * 86400000);
  return `${a.getDate()} ${MONTH_EN[a.getMonth()]} – ${b.getDate()} ${MONTH_EN[b.getMonth()]}, ${a.getFullYear()}`;
};

// Kompakte Nav-Button-Form ("21–27 September, 2026") — das Format, das
// parseNavWeekRange beherrscht und das week-navigation.test.mjs fuer die
// echten Prev/Next-Labels belegt. Das weekLabel-Format ist das des
// ANGEZEIGTEN Headers. Uebergriffs-Wochen fallen zurueck auf weekLabel (das
// Nav-Range-Parse kennt EIN Monats-Fenster pro Label).
const navRangeLabel = (mondayIso) => {
  const a = new Date(mondayIso + 'T00:00:00');
  const b = new Date(a.getTime() + 6 * 86400000);
  if (a.getMonth() !== b.getMonth()) return weekLabel(mondayIso);
  return `${a.getDate()}–${b.getDate()} ${MONTH_EN[a.getMonth()]}, ${a.getFullYear()}`;
};

const buildCalendar = ({
  displayedMonday, events = [], eventsByWeek = null, headerHint = true, miswired = null,
  // Cluster-B2-Knobs (alle optional; Default aendert das bisherige Verhalten NICHT):
  noNavButtons = false,        // keine prev/next-Wochen-Buttons (reiner notReady-Zustand)
  headerAfterReads = null,     // datierter Header erst ab dem N-ten Dokument-Read
  chromeGoneAfterReads = null, // Banner-Chrome (Header+Nav) verschwindet ab dem N-ten Read
  reloadMovesTo = null,        // harter Reload schaltet die View auf diesen Montag
  headerAfterReload = false,   // datierter Header erscheint ab dem ersten Reload
  urlBlankOnReload = false,    // page.url() ist nach dem Reload leer
  gotoMovesTo = null,          // page.goto schaltet die View auf diesen Montag
  blankUrlAfterGoto = null,    // der N-te goto laesst die URL leer (N = 1-basierter Zaehler)
  eventsAfterGoto = null,      // diese Event-Labels erscheinen erst nach dem 2. goto
  stalePrevClick = false,      // prev-Button-Klick aendert die View NICHT
  staleNextClick = false,      // next-Button-Klick aendert die View NICHT
  compactNavLabels = false,    // Nav-Labels im parsebaren Kompakt-Format
                               // ("21–27 September, 2026") statt Header-Form
  // Cluster-B5-Knobs (alle optional; Default aendert das bisherige Verhalten NICHT):
  nextClickJumps = null,       // Array: TAGE-Sprung (addDays) pro next-Klick
                               // (Index = Anzahl der bisher 'next'-Klicks);
                               // Element fehlt -> Default 7. [7,14] laesst
                               // Klick 2 die Zielwoche ueberspringen, ohne
                               // 'overshoot' auszulösen (Vorzeichen passt).
  nextLabelWeek = null,        // ISO-Montag: der next-Button nennt FEST diese Woche
                               // (Label-Konflikt-Szenario; unabhaengig von state.monday)
  noHeaderAfterGoto = false,   // ab dem 2. goto fehlt der datierte Header
                               // (Fernsprung ins Leere: weekAfter wird null)
  headerLabelOverride = null,  // Override fuer das Datumsteil des Header-Labels
                               // (z.B. Kurzwoche "28–29 September, 2026")
  readableNavLabels = false    // locator.first().getAttribute funktioniert: der
                               // Klickpfad liest die Nav-Button-ARIA-Labels und
                               // laeuft ueber die Label-Verriegelung. Ohne Knob
                               // wirft getAttribute (wie ein Label-loser
                               // Chevron-Button) -> altes Verhalten: Klick +
                               // Header-Verifikation, ohne Label-Pruefung.
}) => {
  const state = { monday: displayedMonday, clicks: [], reloads: 0, gotos: [], headerGone: false, reads: 0 };
  // Events der ANGEZEIGTEN Woche — so wie im echten Kalender: navigiert man
  // eine Woche vorwaerts, zeigen sich deren Termine.
  const labelsFor = () => {
    if (eventsAfterGoto && state.gotos.length < 2) return [];
    return typeof eventsByWeek === 'function' ? eventsByWeek(state.monday) : events;
  };
  const nodes = () => {
    const banner = mkNode({ tag: 'DIV', attrs: { role: 'banner' } });
    const list = [banner];
    const chromeGone = chromeGoneAfterReads !== null && state.reads >= chromeGoneAfterReads;
    const headerReady = headerAfterReload
      ? state.reloads >= 1
      : (headerAfterReads === null ? true : state.reads >= headerAfterReads);
    // 'unreadable-after-click': der Header verschwindet nach dem ersten Klick
    // (nicht bewertbarer Klick). 'backwards-after-click': der Button laeuft in
    // die Gegenrichtung (uebersprungene Zielwoche).
    const headerSuppressed = noHeaderAfterGoto && state.gotos.length >= 2;
    if (headerHint && !state.headerGone && !chromeGone && headerReady && !headerSuppressed) {
      const headerDate = headerLabelOverride || weekLabel(state.monday);
      list.push(mkNode({
        tag: 'BUTTON', parent: banner,
        attrs: { 'aria-label': `${headerDate}, Jump to a specific date or date range.` }
      }));
    }
    if (!noNavButtons && !chromeGone) {
      const navFmt = compactNavLabels ? navRangeLabel : weekLabel;
      list.push(mkNode({ tag: 'BUTTON', parent: banner, attrs: { role: 'button', 'aria-label': `Go to previous week ${navFmt(addDays(state.monday, -7))}` } }));
      // nextLabelWeek: der next-Button wirbt FEST mit dieser Woche (Label-Konflikt),
      // unabhaengig davon, wo die View gerade steht. Ohne Knob: altes Verhalten.
      const nextLabelIso = nextLabelWeek ? weekLabel(nextLabelWeek) : navFmt(addDays(state.monday, 7));
      list.push(mkNode({ tag: 'BUTTON', parent: banner, attrs: { role: 'button', 'aria-label': `Go to next week ${nextLabelIso}` } }));
    }
    for (const label of labelsFor()) list.push(mkNode({ tag: 'DIV', attrs: { role: 'button', 'aria-label': label } }));
    return list;
  };
  const doc = () => {
    state.reads++;
    const current = nodes();
    return {
      querySelectorAll: (sel) => current.filter((el) => selectorMatches(el, sel)),
      querySelector: (sel) => current.find((el) => selectorMatches(el, sel)) || null,
      body: { innerText: '' }
    };
  };
  let currentUrl = 'https://outlook.office.com/calendar/view/week';
  const page = {
    url: () => currentUrl,
    async goto(url) {
      state.gotos.push(url);
      currentUrl = blankUrlAfterGoto === state.gotos.length ? '' : url;
      // gotoMovesTo gilt nur fuer die SPAETEREN Follow-up-Gotos (Fallback/
      // Fernsprung) — der initiale Navigations-goto darf die View nicht
      // ueberschreiben, sonst would die Erst-Wartephase die Ziel-View sehen.
      if (gotoMovesTo && state.gotos.length >= 2) state.monday = gotoMovesTo;
      return true;
    },
    // Belegt aus Lauf 5: der harte Reload aendert die View NICHT.
    async reload() {
      state.reloads++;
      if (reloadMovesTo) state.monday = reloadMovesTo;
      if (urlBlankOnReload) currentUrl = '';
      return true;
    },
    async waitForTimeout() { /* keine echte Wartezeit noetig */ },
    // JEDES evaluate sieht den AKTUELLEN DOM-Zustand — genau wie im Browser.
    // Ohne das waere der Header nach einem Klick ein Snapshot und die
    // Verifikation am angezeigten Header koennte nie eine Aenderung sehen.
    async evaluate(fn, arg) { globalThis.document = doc(); return fn(arg); },
    locator(selector) {
      return {
        first() {
          return {
            async getAttribute(name) {
              if (!readableNavLabels) throw new Error('getAttribute not available');
              const el = doc().querySelectorAll(selector)[0];
              return el ? el.getAttribute(name) : null;
            },
            async waitFor() {
              if (!doc().querySelectorAll(selector)[0]) throw new Error('not visible');
            },
            async click() {
              const el = doc().querySelectorAll(selector)[0];
              if (!el) throw new Error('not found');
              const label = String(el.getAttribute('aria-label') || '');
              if (/Go to next week/i.test(label)) {
                if (staleNextClick) { state.clicks.push('next-stale'); return; }
                // nextClickJumps: Wochen-Sprung je next-Klick (Index = Anzahl der
                // bisherigen 'next'-Klicks). Default (oder fehlendes Element): 7.
                const nextIdx = state.clicks.filter((c) => c === 'next').length;
                const jump = Array.isArray(nextClickJumps)
                  ? (nextClickJumps[nextIdx] === undefined ? 7 : nextClickJumps[nextIdx])
                  : 7;
                if (miswired === 'unreadable-after-click') state.headerGone = true;
                state.monday = addDays(state.monday, miswired === 'backwards-after-click' ? -7 : jump);
                state.clicks.push('next');
              }
              else if (/Go to previous week/i.test(label)) {
                if (stalePrevClick) { state.clicks.push('prev-stale'); return; }
                state.monday = addDays(state.monday, -7); state.clicks.push('prev');
              }
              else state.clicks.push('other');
            }
          };
        }
      };
    }
  };
  return { page, state, doc };
};

const realEnsure = browserManager.ensureContext.bind(browserManager);
let activeCalendar = null;
const prevDoc = globalThis.document;
const prevWin = globalThis.window;

describe('ECHTER PFAD: OwaClient.getFreeBusy — Ergebnis-Invarianten', () => {
  before(() => {
    browserManager.ensureContext = async () => ({ page: activeCalendar.page, context: {} });
    browserManager.resetForTest();
    globalThis.window = { getComputedStyle: () => ({ display: 'block', visibility: 'visible', position: 'static' }) };
  });
  after(() => {
    browserManager.ensureContext = realEnsure;
    globalThis.document = prevDoc;
    globalThis.window = prevWin;
  });

  const run = async (cal, start, end) => {
    activeCalendar = cal;
    const client = new OwaClient();
    return client.getFreeBusy({ start, end });
  };

  // =====================================================================
  // FIX 4 — busySlotsReliable vs. die eigene Widerspruchs-Warnung
  // =====================================================================
  test('FIX 4: 6 echte Event-Knoten, 0 Busy-Slots -> busySlotsReliable === false', async () => {
    // ZIELWOCHE steht im Header. Die 6 Knoten sind "Free"-Marker (Urlaub/Frei):
    // parsebar, also Event-Knoten, aber per Definition keine BELEGUNG.
    // dataQuality ist damit 'verified' (Woche verifiziert, Knoten gelesen) und
    // busySlots ist leer.
    // In Lauf 2 stand hier busySlotsReliable:true GLEICHZEITIG mit der eigenen
    // Warnung "18 Event-Element(e) im DOM gefunden, aber 0 Busy-Slots extrahiert".
    const events = [
      'Urlaub, all day event, Monday, September 28, 2026, Free',
      'Urlaub, all day event, Tuesday, September 29, 2026, Free',
      'Urlaub, all day event, Wednesday, September 30, 2026, Free',
      'Frei, all day event, Thursday, October 1, 2026, Free',
      'Frei, all day event, Friday, October 2, 2026, Free',
      'Frei, all day event, Saturday, October 3, 2026, Free'
    ];
    const cal = buildCalendar({ displayedMonday: '2026-09-28', events });
    const res = await run(cal, '2026-09-28', '2026-10-04');
    assert.equal(res.status, 'ok', JSON.stringify(res.error || res.note).slice(0, 400));
    assert.ok(res.diagnostics, 'es MUSS Diagnostik geben (unzuverlaessig)');
    assert.equal(res.diagnostics.eventElementsFound, 6, `6 Event-Knoten gelesen (war ${res.diagnostics.eventElementsFound})`);
    assert.equal(res.busySlots.length, 0);
    assert.match(res.diagnostics.warning || '', /Widerspruch: 6 Event-Element\(e\) im DOM gefunden, aber 0 Busy-Slots extrahiert/,
      'die eigene Widerspruchs-Warnung entsteht');
    assert.equal(res.busySlotsReliable, false,
      'INVARIANTE: Widerspruchswarnung => busySlotsReliable === false');
    // Die Woche selbst war verifiziert — der Fix darf nichts ueberkorrigieren.
    assert.equal(res.weekVerified, true);
    assert.equal(res.dataQuality, 'verified');
  });

  test('FIX 4: ohne Widerspruch bleibt busySlotsReliable true (kein Ueberkorrigieren)', async () => {
    const events = [
      'TeamSync, 10:00 to 11:00, Monday, September 28, 2026, Busy',
      'Review, 14:00 to 15:00, Tuesday, September 29, 2026, Busy'
    ];
    const cal = buildCalendar({ displayedMonday: '2026-09-28', events });
    const res = await run(cal, '2026-09-28', '2026-10-04');
    assert.equal(res.status, 'ok', JSON.stringify(res.error || res.note).slice(0, 400));
    assert.equal(res.busySlots.length, 2, `zwei Slots extrahiert (war ${res.busySlots.length})`);
    assert.equal(res.busySlotsReliable, true, 'ohne Widerspruch bleibt es zuverlaessig');
    assert.equal(res.diagnostics, undefined, 'und es wird keine Diagnostik beigelegt');
    assert.equal(cal.state.clicks.length, 0, 'die Zielwoche stand bereits im Header — 0 Klicks');
  });

  // =====================================================================
  // FIX 1/2/3 im Ergebnis: die Navigation ist gerichtet, verifiziert, begrenzt
  // =====================================================================
  test('FIX 1+3: eine Woche zurueck -> genau EIN Klick, dann Zielwoche gelesen', async () => {
    // Die View steht auf KW 39 (21.-27.09.), angefragt ist KW 40 (28.09.-04.10.).
    // Genau der Live-Fall aus Lauf 5 Aufruf 1 - dort wurden 6 Klicks in einer
    // Schleife (prev/next/prev/next) abgesetzt und dann 'max-clicks' gemeldet.
    const eventsByWeek = (mondayIso) => (mondayIso === '2026-09-28'
      ? ['TeamSync, 10:00 to 11:00, Monday, September 28, 2026, Busy',
        'Review, 14:00 to 15:00, Tuesday, September 29, 2026, Busy']
      : ['UKO TP GM, 11:00 to 12:00, Monday, September 21, 2026, Busy',
        'MKK Nachbereitung, 08:00 to 10:00, Monday, September 21, 2026, Busy']);
    const cal = buildCalendar({ displayedMonday: '2026-09-21', eventsByWeek });
    const res = await run(cal, '2026-09-28', '2026-10-04');
    // Ein Klick "next" bringt von KW 39 auf KW 40; danach wird die Zielwoche
    // am ANGEZEIGTEN Header verifiziert und es wird NICHT weitergeklickt.
    assert.deepEqual(cal.state.clicks, ['next'], `genau ein Klick in eine Richtung (war ${JSON.stringify(cal.state.clicks)})`);
    assert.equal(res.status, 'ok', JSON.stringify(res.error || res.note).slice(0, 400));
    assert.equal(res.renderedWeek.startDate, '2026-09-28', 'die Zielwoche ist angezeigt');
    assert.equal(res.renderedWeek.endDate, '2026-10-04');
    assert.equal(res.weekVerified, true);
    assert.equal(res.busySlots.length, 2, 'die Events der ZIELWOCHE sind extrahiert');
    assert.equal(res.busySlotsReliable, true);
    assert.equal(res.diagnostics, undefined, 'sauberer Lauf -> keine Diagnostik');
  });

  test('FIX 3: die Navigation ist auf 2 Klicks begrenzt (kein Blindklicken)', async () => {
    // Die View steht DREI Wochen vor der Zielwoche. Mit 6 Klicks (alt) waeren
    // das 3 Klicks vorwaerts; erlaubt sind laut Anforderung 2.
    const cal = buildCalendar({
      displayedMonday: '2026-09-07',
      events: ['TeamSync, 10:00 to 11:00, Monday, September 7, 2026, Busy']
    });
    const res = await run(cal, '2026-09-28', '2026-10-04');
    assert.ok(cal.state.clicks.length <= 2, `maximal 2 Klicks (war ${cal.state.clicks.length}: ${JSON.stringify(cal.state.clicks)})`);
    // Der ehrliche Abbruchgrund, kein stilles Durchrutschen in "falsche Daten".
    assert.notEqual(res.status, 'ok', 'die Zielwoche wurde nicht erreicht — das muss als Abbruch sichtbar sein');
    assert.ok(/max-clicks|too-far/.test((res.diagnostics && res.diagnostics.abortReason) || ''),
      `ehrlicher Abbruchgrund (war ${res.diagnostics && res.diagnostics.abortReason})`);
    assert.ok(!res.busySlots || res.busySlots.length === 0, 'es werden keine Daten der falschen Woche zurueckgegeben');
  });

  test('FIX 3: der Reload wird versucht, aber NICHT als Beleg der View gewertet', async () => {
    // Lauf 5: urlAfterNavigation korrekt (startdate=2026-09-28), View KW 39.
    // Der Reload darf die Beweislast nicht auf die URL verlagern.
    const cal = buildCalendar({
      displayedMonday: '2026-09-21',
      events: ['UKO TP GM, 11:00 to 12:00, Monday, September 21, 2026, Busy']
    });
    const res = await run(cal, '2026-09-28', '2026-10-04');
    // Egal ob der Reload zuegig: die View wird am Header verifiziert.
    assert.equal(res.renderedWeek.startDate, '2026-09-28', 'die View ist am Header verifiziert, nicht an der URL');
    assert.ok(!/Primärsignal/.test(res.note || ''), 'der Hinweistext behauptet keine URL-Garantie');
  });

  test('FIX 3: ein Button in die Gegenrichtung -> ehrlicher Abbruch, kein Weiterklicken', async () => {
    // "Go to next week" bewegt die View ZURUECK. Der Klick hat damit die
    // Zielwoche uebersprungen — weiterzuklicken waere Blindklicken (in Lauf 5
    // sind daraus 6 Klicks prev/next/prev/next geworden).
    const cal = buildCalendar({
      displayedMonday: '2026-09-21',
      miswired: 'backwards-after-click',
      events: ['UKO TP GM, 11:00 to 12:00, Monday, September 21, 2026, Busy']
    });
    const res = await run(cal, '2026-09-28', '2026-10-04');
    assert.equal(cal.state.clicks.length, 1, `genau EIN Klick, dann Abbruch (war ${JSON.stringify(cal.state.clicks)})`);
    assert.notEqual(res.status, 'ok', 'die Zielwoche wurde nicht erreicht');
    assert.equal(res.diagnostics.abortReason, 'week-overshoot',
      'der Abbruch benennt die tatsaechliche Ursache');
  });

  test('FIX 3: Header nach dem Klick unlesbar -> ehrlicher Abbruch, kein "changed"-Fortsetzen', async () => {
    // In Lauf 5 hielt genau das die Schleife am Leben: 'changed' ohne Zielbezug.
    const cal = buildCalendar({
      displayedMonday: '2026-09-21',
      miswired: 'unreadable-after-click',
      events: ['UKO TP GM, 11:00 to 12:00, Monday, September 21, 2026, Busy']
    });
    const res = await run(cal, '2026-09-28', '2026-10-04');
    assert.equal(cal.state.clicks.length, 1, `genau EIN Klick, dann Abbruch (war ${JSON.stringify(cal.state.clicks)})`);
    assert.equal(res.diagnostics.abortReason, 'click-unverified',
      'ein nicht bewertbarer Klick wird benannt, nicht durch Wiederholung "geprueft"');
    // Und das Ergebnis behauptet nichts, was es nicht weiss: ohne lesbaren
    // Header gibt es keine Wochen-Verifikation und keine belastbaren Slots.
    assert.equal(res.weekVerified, false);
    assert.equal(res.busySlotsReliable, false);
    assert.equal(res.diagnostics.headerReadError, 'no-displayed-header');
  });

  // =====================================================================
  // FIX 2 im Ergebnis: Header der falschen Woche + Events ausserhalb
  // =====================================================================
  test('FIX 2: Header der falschen Woche -> 0 Busy-Slots und unzuverlaessig', async () => {
    // Die View bleibt auf KW 39 (der Klickpfad erreicht sie nicht, weil der
    // Aufruf bei 1 Klick abbrichst bzw. der Header KW 39 sagt) und die 2 Events
    // liegen in KW 39. Nach FIX 2 ist das ein Gegenbeleg: busySlots bleibt
    // leer und unzuverlaessig.
    const cal = buildCalendar({
      displayedMonday: '2026-09-21',
      events: [
        'UKO TP GM, 11:00 to 12:00, Monday, September 21, 2026, Busy',
        'MKK Nachbereitung, 08:00 to 10:00, Tuesday, September 22, 2026, Busy'
      ]
    });
    const res = await run(cal, '2026-09-28', '2026-10-04');
    assert.equal(res.busySlots.length, 0, 'keine Events der falschen Woche als Belegung');
    assert.equal(res.busySlotsReliable, false);
    assert.ok(res.diagnostics, 'Diagnostik muss den Gegenbeleg zeigen');
  });

  // =====================================================================
  // BATCH 7a — getFreeBusy: Fehlerpfade + Klick-/Wartepfade
  // (Validierung, no-calendar-tab, early-no-dated-header, view-not-ready,
  //  GUARD 2, Multi-Wochen-Fallback, Event-Wartephase)
  //
  // Zeit-Strategie: die Warteschleifen haengen am GLOBALLEN Date.now (nicht am
  // injizierbaren `now`-Parameter). Ein Time-Warp (+X ms pro Call) treibt alle
  // Budgets sofort in die Erschoepfung, ohne echte Sekunden zu verbrennen.
  // =====================================================================

  const warpTime = (msPerCall, fn) => {
    const realNow = Date.now;
    let calls = 0;
    Date.now = () => { calls++; return realNow() + calls * msPerCall; };
    return Promise.resolve(fn()).finally(() => { Date.now = realNow; });
  };

  test('Validierung: ohne start/end wird geworfen (einziger Throw-Pfad)', async () => {
    const client = new OwaClient();
    await assert.rejects(() => client.getFreeBusy({ start: '2026-09-28' }), /start.*end|Parameter/);
    await assert.rejects(() => client.getFreeBusy({ end: '2026-10-04' }), /Parameter/);
    await assert.rejects(() => client.getFreeBusy({}), /Parameter/);
  });

  test('kein Kalender-Tab erreichbar -> error + abortReason no-calendar-tab', async () => {
    // goto aendert die URL NICHT und die URL enthaelt nie /calendar:
    // beide gotoCalendar-Versuche (optimizedUrl, provenUrl) scheitern.
    const cal = buildCalendar({ displayedMonday: '2026-09-21' });
    cal.page.url = () => 'https://outlook.office.com/mail/inbox';
    cal.page.goto = async () => true;
    const res = await warpTime(10000, () => run(cal, '2026-09-28', '2026-10-04'));
    assert.equal(res.status, 'error');
    assert.match(res.error, /Kalender-Tab konnte nicht erreicht werden/);
    assert.equal(res.diagnostics.abortReason, 'no-calendar-tab');
    assert.equal(res.diagnostics.budget.usedMs > 0, true, 'Budget-Report ist gefuellt');
  });

  test('FRUEHER ABBRUCH: kein Header, keine Events, Restbudget < Eskalationsschwelle', async () => {
    // Leerer Kalender-Tab (kein Banner, keine Events) + Time-Warp +12s/Call:
    // das 45s-Gesamtbudget laeuft vor dem Early-Check in die Erschoepfung
    // (Restbudget < FREEBUSY_MIN_REMAINING_FOR_ESCALATION_MS = 12000).
    const cal = buildCalendar({ displayedMonday: '2026-09-21' });
    cal.doc = () => ({ querySelectorAll: () => [], querySelector: () => null, body: { innerText: '' } });
    cal.page.evaluate = async (fn, arg) => { globalThis.document = cal.doc(); return fn(arg); };
    const res = await warpTime(12000, () => run(cal, '2026-09-28', '2026-10-04'));
    assert.equal(res.status, 'error');
    assert.match(res.error, /Früher Abbruch|keinen datierten Wochen-Header/);
    assert.equal(res.diagnostics.abortReason, 'early-no-dated-header');
  });

  test('ZUSTAND 1: Ansicht nicht bereit -> Warten + 1x Reload der startdate-URL -> view-not-ready', async () => {
    // Header nie datierbar (kein Banner-Text, keine Nav-Buttons), keine Events.
    // WICHTIG: page.evaluate muss auf den UEBERSCHRIEBENEN Fake-DOM zeigen —
    // die interne doc()-Closure von buildCalendar wuerde sonst weiter die
    // Nav-Buttons liefern (der Klickpfad haehte sonst durch).
    const cal = buildCalendar({ displayedMonday: '2026-09-21' });
    cal.doc = () => ({
      querySelectorAll: () => [],
      querySelector: () => null,
      body: { innerText: 'Work week' }
    });
    cal.page.evaluate = async (fn, arg) => { globalThis.document = cal.doc(); return fn(arg); };
    const res = await warpTime(1000, () => run(cal, '2026-09-28', '2026-10-04'));
    assert.equal(cal.state.reloads, 1, 'der harte Reload der startdate-URL wird GENAU EINMAL versucht');
    assert.equal(res.diagnostics.abortReason, 'view-not-ready');
    // Der Grund ist im renderedWeek-Objekt (readError), NICHT in diagnostics.headerReadError
    // (das wird erst spaeter in der Ergebnis-Assembly gesetzt — GUARD 2 returnt frueher).
    assert.equal(res.renderedWeek.readError, 'no-displayed-header');
    const probe = (res.diagnostics.weekButtonProbe || []).find((e) => e.guard === 'view-not-ready');
    assert.ok(probe, 'der Klickpfad protokolliert die Guard-Verweigerung');
    assert.ok(probe.waitedMs >= 0, 'der Probe-Eintrag nennt die gewartete Zeit');
  });

  test('GUARD 2: Kalenderansicht nicht geladen (kein Header, keine Events, Budget reicht)', async () => {
    // Kein Header/keine Events, aber das Restbudget traegt die Eskalationsleiter
    // (kein Early-Return): nach der Schleife greift GUARD 2.
    const cal = buildCalendar({ displayedMonday: '2026-09-21' });
    cal.doc = () => ({ querySelectorAll: () => [], querySelector: () => null, body: { innerText: '' } });
    cal.page.evaluate = async (fn, arg) => { globalThis.document = cal.doc(); return fn(arg); };
    const res = await warpTime(1000, () => run(cal, '2026-09-28', '2026-10-04'));
    assert.equal(res.status, 'error');
    assert.match(res.error, /Kalenderansicht nicht geladen/);
    assert.equal(res.diagnostics.abortReason, 'view-not-ready');
    assert.equal(cal.state.reloads, 1);
  });

  test('Multi-Wochen: Klick scheitert -> 1x goto-Fallback -> ehrlicher button-Abbruch', async () => {
    // Lesbarer Header der FALSCHEN Woche (2026-10-19), angefragt KW 41
    // (2026-10-12) — aber KEINE Nav-Buttons im DOM: jeder Klick-Kandidat
    // fehlt -> !r.clicked -> EIN goto-Fallback (provenUrl, kein startdate)
    // -> dann 'no-week-button'.
    const cal = buildCalendar({ displayedMonday: '2026-10-19' });
    const banner = mkNode({
      tag: 'DIV', attrs: { role: 'banner', 'aria-label': `${weekLabel('2026-10-19')}, Jump to a specific date or date range.` }
    });
    cal.doc = () => ({ querySelectorAll: () => [banner], querySelector: () => banner, body: { innerText: '' } });
    cal.page.evaluate = async (fn, arg) => { globalThis.document = cal.doc(); return fn(arg); };
    // locator auch ueberschreiben: die interne Closure wuerde sonst die
    // prev/next-Buttons aus dem ECHTEN Fake-DOM liefern (Klick waere moeglich).
    cal.page.locator = () => ({
      first: () => ({
        async waitFor() { throw new Error('not visible'); },
        async click() { throw new Error('not found'); }
      })
    });
    const res = await run(cal, '2026-10-12', '2026-10-18');
    assert.deepEqual(cal.state.clicks, [], 'es wird NICHT geklickt (keine Kandidaten)');
    assert.equal(cal.state.gotos.length, 2, 'optimizedUrl + EIN provenUrl-Fallback');
    assert.ok(cal.state.gotos[1].includes('/calendar/view/week'), 'Fallback zielt auf die bewaehrte Kalender-URL');
    assert.ok(!cal.state.gotos[1].includes('startdate='), 'der Fallback traegt KEINEN startdate-Parameter');
    assert.notEqual(res.status, 'ok', 'die Zielwoche wurde nicht erreicht');
    assert.equal(res.diagnostics.abortReason, 'no-week-button', 'ehrlicher Abbruchgrund');
  });

  test('Event-Wartephase: Daten der Zielwoche werden trotz spaetem Render extrahiert', async () => {
    // eventsByWeek liefert die Events erst NACH dem Klick (KW 40). Die
    // Wartephase (makeEventObserver + waitForCalendarEvents) pollt auf
    // datumsqualifizierte Treffer und die Abschluss-Sammlung liest 2 Slots.
    const eventsByWeek = (mondayIso) => (mondayIso === '2026-09-28'
      ? ['TeamSync, 10:00 to 11:00, Monday, September 28, 2026, Busy',
        'Review, 14:00 to 15:00, Tuesday, September 29, 2026, Busy']
      : []);
    const cal = buildCalendar({ displayedMonday: '2026-09-21', eventsByWeek });
    const res = await run(cal, '2026-09-28', '2026-10-04');
    assert.equal(res.status, 'ok', JSON.stringify(res.error || res.note).slice(0, 400));
    assert.equal(res.busySlots.length, 2, `zwei Slots der Zielwoche (war ${res.busySlots.length})`);
    assert.equal(res.busySlotsReliable, true);
    assert.equal(res.diagnostics, undefined, 'sauberer Lauf -> keine Diagnostik');
    assert.deepEqual(cal.state.clicks, ['next'], 'ein Klick in die Zielwoche');
  });

  // =====================================================================
  // Cluster B2 (2027-01-02): Zustandsuebergaenge der Wochen-Schleife —
  // Warte-liefert-Ziel, Re-Poll-Upgrade/-Ohne, Richtungs-Verriegelung,
  // Fernsprung-Ereignisse, Budget-Erschoepfung in der Schleife,
  // Chrome-Verlust im Klickpfad (viewNotReady-Guard).
  // =====================================================================
  describe('Wochen-Schleife: Zustandsuebergaenge (Cluster B2)', () => {

    test('Warten liefert die Zielwoche -> kein Reload, kein Klick, Erfolg', async () => {
      // Zustand 1 (kein Header, keine Nav-Buttons) -> waitForViewReady pollt;
      // ab Read 4 erscheint der datierte Header der ZIELWOCHE -> exhausted:false
      // -> Continue -> Zielwoche -> Break OHNE Reload/Klick.
      const cal = buildCalendar({
        displayedMonday: '2026-09-28',
        noNavButtons: true,
        headerAfterReads: 4,
        events: ['TeamSync, 10:00 to 11:00, Monday, September 28, 2026, Busy']
      });
      const res = await run(cal, '2026-09-28', '2026-10-04');
      assert.equal(cal.state.reloads, 0, 'der Header kam beim Warten — kein Reload noetig');
      assert.equal(cal.state.clicks.length, 0, 'Zielwoche beim ersten lesbaren Read — kein Klick');
      assert.equal(res.status, 'ok', JSON.stringify(res.error || res.note).slice(0, 300));
      assert.equal(res.weekVerified, true);
      assert.equal(res.busySlots.length, 1);
    });

    test('Re-Poll: nav-abgeleitete Zielwoche ohne datierten Header bleibt unbestaetigt', async () => {
      // headerHint:false -> kein datierter Header; die Prev/Next-Labels
      // (Kompakt-Format) liefern eine NAV-ABLEITUNG der Zielwoche. Die ist
      // kein Nachweis: der Re-Poll findet keinen lesbaren Header ->
      // weekVerified false.
      const cal = buildCalendar({
        displayedMonday: '2026-09-28',
        headerHint: false,
        compactNavLabels: true,
        events: ['TeamSync, 10:00 to 11:00, Monday, September 28, 2026, Busy']
      });
      const res = await warpTime(500, () => run(cal, '2026-09-28', '2026-10-04'));
      assert.equal(res.weekVerified, false, 'nav-Ableitung ist kein Wochen-Nachweis');
      assert.equal(res.busySlotsReliable, false, 'ohne Wochen-Nachweis keine belastbaren Slots');
    });

    test('Re-Poll: Header erscheint waehrend des Re-Polls -> Upgrade auf verifiziert', async () => {
      // Read 1 (Wochen-Read der Erst-Wartephase) ist noch ohne Header
      // (headerAfterReads hoeher als die Erst-Reads) -> nav-Ableitung.
      // Der Re-Poll liest spaeter und findet den datierten Header ->
      // upgraded -> weekVerified true.
      const cal = buildCalendar({
        displayedMonday: '2026-09-28',
        headerAfterReads: 5,
        compactNavLabels: true,
        events: ['TeamSync, 10:00 to 11:00, Monday, September 28, 2026, Busy']
      });
      const res = await warpTime(500, () => run(cal, '2026-09-28', '2026-10-04'));
      assert.equal(res.status, 'ok', JSON.stringify(res.error || res.note).slice(0, 300));
      assert.equal(res.weekVerified, true, 'der Re-Poll hat den datierten Header gelesen');
      assert.equal(res.busySlotsReliable, true);
    });

    test('Richtungs-Verriegelung: goto-Fallback kippt die Richtung -> week-overshoot', async () => {
      // View KW 41, Ziel KW 40 -> Richtung -1 verriegelt. Der prev-Klick wirkt
      // NICHT (stale) -> !r.clicked -> EIN goto-Fallback springt auf KW 38.
      // Neues Delta +2 -> Richtung +1 widerspricht der Verriegelung ->
      // ehrlicher 'week-overshoot'-Abbruch, kein Blindklicken.
      const cal = buildCalendar({
        displayedMonday: '2026-10-05',
        stalePrevClick: true,
        gotoMovesTo: '2026-09-14',
        events: ['TeamSync, 10:00 to 11:00, Monday, October 5, 2026, Busy']
      });
      const res = await run(cal, '2026-09-28', '2026-10-04');
      assert.equal(res.status, 'error');
      assert.equal(res.diagnostics.abortReason, 'week-overshoot',
        'ein Richtungswechsel bricht ehrlich ab (war ' + (res.diagnostics && res.diagnostics.abortReason) + ')');
      assert.deepEqual(cal.state.clicks, ['prev-stale', 'prev-stale'],
        'jeder prev-Kandidat wurde probiert und war wirkungslos');
    });

    test('Fernsprung: Events erscheinen erst nach dem goto -> hasEvents rechts + too-far', async () => {
      // View KW 37, Ziel KW 40 (Delta +3 > MAX) -> Fernsprung. Vorher gibt es
      // KEINE Events (hasEvents false); der goto bringt sie -> die rechte Seite
      // von `hasEvents || retry.hasEvents` wird ausgewertet. Die View bleibt
      // falsche Woche -> zweiter Durchlauf: 'too-far'. Die leere URL nach dem
      // 2. goto wird als null in navAttempts protokolliert (URL ist kein Beleg).
      const cal = buildCalendar({
        displayedMonday: '2026-09-07',
        eventsAfterGoto: ['TeamSync, 10:00 to 11:00, Monday, September 28, 2026, Busy'],
        blankUrlAfterGoto: 2
      });
      const res = await warpTime(500, () => run(cal, '2026-09-28', '2026-10-04'));
      assert.equal(res.status, 'error');
      assert.equal(res.diagnostics.abortReason, 'too-far',
        'drei Wochen entfernt und der Fernsprung hat nichts bewegt -> too-far');
      const jump = (res.diagnostics.navAttempts || []).find((a) => a.kind === 'startdate-far-jump');
      assert.ok(jump, 'der Fernsprung ist als VERSUCH protokolliert');
      assert.equal(jump.url, null, 'eine leere URL wird ehrlich als null gemeldet');
      assert.equal(jump.movedView, false, 'die View hat sich nicht bewegt');
    });

    test('Budget-Erschoepfung IN der Schleife -> ehrlicher budget-Abbruch', async () => {
      // Lesbarer Header der falschen Woche (KW 39), Time-Warp +5s/Call: das
      // 45s-Gesamtbudget laeuft innerhalb der Schleife in die Erschoepfung —
      // der Abbruch nennt 'budget' statt der falschen Woche Daten zu geben.
      const cal = buildCalendar({
        displayedMonday: '2026-09-21',
        events: ['UKO TP GM, 11:00 to 12:00, Monday, September 21, 2026, Busy']
      });
      const res = await warpTime(5000, () => run(cal, '2026-09-28', '2026-10-04'));
      assert.equal(res.status, 'error');
      assert.equal(res.diagnostics.abortReason, 'budget',
        'Budget-Abbruch in der Schleife (war ' + (res.diagnostics && res.diagnostics.abortReason) + ')');
    });

    test('Klickpfad: Chrome verschwindet -> viewNotReady-Guard, Warten, Reload, ehrlicher Abbruch', async () => {
      // Die Erst-Wartephase liest noch den Header (KW 39, falsche Woche),
      // aber KEINE Events (hasEvents bleibt false). Ab Read 5 verschwindet
      // die komplette Banner-Chrome: die Erst-Wartephase hat den Header noch
      // gesehen, der frische Guard-Read im Klickpfad findet die Ansicht
      // nicht gerendert -> viewNotReady-Guard (KEIN Klick, 'guard-vor-klick'
      // MIT verbrauchtem Wartebudget), zurueck in die Schleife: Warten +
      // 1x Reload -> ehrlicher Abbruch 'view-not-ready'.
      const cal = buildCalendar({
        displayedMonday: '2026-09-21',
        chromeGoneAfterReads: 5
      });
      const res = await warpTime(1000, () => run(cal, '2026-09-28', '2026-10-04'));
      assert.equal(res.status, 'error');
      assert.equal(cal.state.clicks.length, 0, 'der Guard verbietet den Klick auf ungerenderter Ansicht');
      assert.equal(cal.state.reloads, 1, 'der Notweg (1x Reload der startdate-URL) wird versucht');
      assert.equal(res.diagnostics.abortReason, 'view-not-ready',
        'ehrlicher Abbruch nach verbrauchtem Wartebudget (war ' + (res.diagnostics && res.diagnostics.abortReason) + ')');
    });
  });

  // =====================================================================
  // Cluster B5 (2027-01-02): Eskalations- und Guard-Zweige der
  // Wochenkorrektur-Schleife (src/owa.js ~6273–6620):
  //   - 6354  Warten liefert Zustandfrisch-Bewertung (Continue)
  //   - 6372/6375  Reload-Ereignis: leere URL + movedView (beide Seiten)
  //   - 6394  Delta 0 bei nicht-enthaltener Zielwoche -> Break ohne Klick
  //   - 6396  Klick-Limit nach ueberspringendem zweitem Klick
  //   - 6414  Fernsprung ohne Header nach dem goto -> weekAfter null
  //   - 6458  Label-Konflikt (fremde next-Woche) -> kein Klick
  //   - 6507  hasEvents-Rechtsauswertung nach wirksamem Klick
  //   - 6518  GUARD 1 mit abortReason 'none' -> 'week-mismatch'
  // Unerreichbar (Beweis, vgl. Schlussverzeichnis im Branch-Report):
  //   6352/6368-Rechts (waitForViewReady.rendered ist immer ein Objekt),
  //   6424 (Burn-Ceiling ~34–36s < noetige ~39,5s; jede Eskalation ist
  //   once-only und wiederholt sie abbricht), 6439 (weekConfirmedAfterClick
  //   ist nach jedem 6505-Klick zwingend true: 'advanced' => startDate gesetzt),
  //   6452/6474/6482-Rechts (r.week ist immer ein Objekt: collectCalendarCandidates
  //   faengt seine Errors, readRenderedCalendarWeek wirft nie),
  //   6525/6526-Rechts (jede Resolve-Pfad liefert startDate+endDate+text zusammen),
  //   6541-Rechts (jeder Schleifen-Ende ohne startDate setzt vorher abortReason).
  // =====================================================================
  describe('Wochen-Schleife: Eskalations- und Guard-Zweige (Cluster B5)', () => {

    test('Warten in der Schleife: Header erscheint erst in einem Schleifen-Poll -> Continue, kein Reload, kein Klick', async () => {
      // Die Erst-Wartephase (waitForCalendarRendered) endet ueber die Event-
      // Gnadenfrist, BEVOR der datierte Header da ist. Die Schleifen-Wartephase
      // (waitForWeekViewReady) pollt dann NEU — erscheint der Header in einem
      // dieser Polls, kommt exhausted:false zurueck -> Continue (6354) ->
      // Zustand frisch bewertet -> Zielwoche -> Break OHNE Reload/Klick.
      // headerAfterReads wird als enger Fenster-Shotgun (4..6) gefahren: die
      // Read-Num am Schleifen-Einstieg haengt von Diagnose-/Poll-Zahl ab;
      // jedes Fensterende bleibt behaviour-neutral (ok, 0 Reloads, 0 Klicks).
      // Ab N=7 verbraucht die Schleifen-Wartephase ihr Settle-Fenster,
      // BEVOR Read N erreicht ist -> Notfall-Reload -> erhohlung (Pfad, den
      // der Test 'Reload bringt eine lesbare Woche' bereits belegt).
      for (const n of [4, 5, 6]) {
        const cal = buildCalendar({
          displayedMonday: '2026-09-28',
          noNavButtons: true,
          headerAfterReads: n,
          events: ['TeamSync, 10:00 to 11:00, Monday, September 28, 2026, Busy']
        });
        const res = await warpTime(1000, () => run(cal, '2026-09-28', '2026-10-04'));
        assert.equal(res.status, 'ok', `N=${n}: ` + JSON.stringify(res.error || res.note).slice(0, 300));
        assert.equal(cal.state.reloads, 0, `N=${n}: der Header kam beim Warten — kein Reload`);
        assert.equal(cal.state.clicks.length, 0, `N=${n}: Zielwoche beim ersten lesbaren Read — kein Klick`);
        assert.equal(res.weekVerified, true, `N=${n}: datierter Header der Zielwoche`);
      }
    });

    test('Fernsprung ins Leere: nach dem goto kein Header -> weekAfter null, Reload-URL null, view-not-ready', async () => {
      // View KW 37 (07.09.), Ziel KW 40 (28.09.): Delta +3 -> Fernsprung. Der
      // goto unterdrueckt den Header (noHeaderAfterGoto) -> retry liest KEINEN
      // datierten Header -> weekAfter wird ehrlich null (6414-Rechts). Der
      // anschliessende Notfall-Reload laeuft auf eine leere URL (6372-Rechts).
      // Am Ende: GUARD 2 'view-not-ready'. Beweis fuer die beiden Versuche ist
      // der Harness-Zustand (2 gotos = Erstnavigation + Fernsprung, 1 Reload);
      // die Diagnostik von GUARD 2 fuehrt navAttempts nicht (nur GUARD 1) —
      // das ist Diagnose-Umfang, keine Verhaltensbehauptung dieses Tests.
      const cal = buildCalendar({
        displayedMonday: '2026-09-07',
        noHeaderAfterGoto: true,
        urlBlankOnReload: true
      });
      const res = await warpTime(500, () => run(cal, '2026-09-28', '2026-10-04'));
      assert.equal(res.status, 'error');
      assert.match(res.error, /Kalenderansicht nicht geladen/);
      assert.equal(res.diagnostics.abortReason, 'view-not-ready');
      assert.equal(cal.state.reloads, 1, 'der harte Reload der startdate-URL wird genau einmal versucht');
      assert.equal(cal.state.gotos.length, 2, 'optimierte Navigation + EIN Fernsprung-goto');
      assert.equal(cal.state.clicks.length, 0, 'die Ansicht war nie klickbereit — es wurde nicht geklickt');
      assert.equal(res.renderedWeek.startDate, null, 'nach dem goto ist kein datierter Header mehr lesbar — ehrlich null');
    });

    test('Reload bringt eine lesbare Woche: movedView true + leere URL als null', async () => {
      // Zustand 1 (kein Header, keine Buttons, keine Events) -> Wartebudget
      // verbraucht -> EIN harter Reload. headerAfterReload macht den Header erst
      // ab dem ersten Reload lesbar (reloadMovesTo: 21.09. — absichtlich FALSCH
      // relativ zur Zielwoche 28.09.): das reload-Ereignis belegt damit movedView
      // TRUE ( weekAfter !== weekBefore=null) bei gleichzeitig leer URL (null).
      // Danach: Klickpfad ohne Buttons -> goto-Fallback -> 'no-week-button'.
      const cal = buildCalendar({
        displayedMonday: '2026-09-21',
        noNavButtons: true,
        headerAfterReload: true,
        reloadMovesTo: '2026-09-21',
        urlBlankOnReload: true
      });
      const res = await warpTime(500, () => run(cal, '2026-09-28', '2026-10-04'));
      assert.equal(cal.state.reloads, 1, 'genau ein harter Reload der startdate-URL');
      assert.equal(cal.state.clicks.length, 0, 'keine Klicks (keine Buttons im DOM)');
      assert.equal(res.status, 'error');
      assert.equal(res.diagnostics.abortReason, 'no-week-button',
        'nach dem Reload reicht der Klickpfad ohne Buttons zum ehrlichen Abbruch');
      const reload = (res.diagnostics.navAttempts || []).find((a) => a.kind === 'startdate-reload');
      assert.ok(reload, 'das Reload-Ereignis ist protokolliert');
      assert.equal(reload.url, null, 'die leere URL nach dem Reload wird ehrlich als null gemeldet');
      assert.equal(reload.weekBefore, null, 'vor dem Reload war kein datierter Header lesbar');
      assert.equal(reload.weekAfter, '2026-09-21', 'nach dem Reload ist die (falsche) Woche lesbar');
      assert.equal(reload.movedView, true, 'die View hat sich tatsaechlich bewegt — das wird belegt, nicht behauptet');
    });

    test('Kurz gerenderte Woche (28.–29.09.) bei angefragtem Mittwoch: Delta 0 -> week-mismatch', async () => {
      // Der Header deckt nur Montag/Dienstag ab ("28–29 September, 2026"),
      // angefragt ist MITTWOCH (Range-Start 30.09., Montag der Zielwoche 28.09.):
      // Die gerenderte Woche enthaelt den Ziel-Start NICHT (wrongWeek), das Delta
      // zum Montag der Zielwoche ist aber 0 — die Schleife bricht ohne Klick ab
      // (6394) und GUARD 1 meldet die Diskrepanz mit abortReason 'week-mismatch'
      // (rechter Ast von `abortReason !== 'none' ? abortReason : 'week-mismatch'`,
      // weil die Schleife nie einen Abbruchgrund gesetzt hat).
      const cal = buildCalendar({
        displayedMonday: '2026-09-28',
        headerLabelOverride: '28–29 September, 2026'
      });
      const res = await warpTime(500, () => run(cal, '2026-09-30', '2026-10-04'));
      assert.equal(res.status, 'error');
      assert.match(res.error, /zeigt nicht die angefragte Woche/);
      assert.equal(res.diagnostics.abortReason, 'week-mismatch',
        'GUARD 1 benennt die Diskrepanz selbst (Schleifen-abortReason war "none")');
      assert.deepEqual(cal.state.clicks, [], 'Delta 0 -> kein Klick, kein Blindprogramm');
      assert.equal(res.renderedWeek.startDate, '2026-09-28');
      assert.equal(res.renderedWeek.endDate, '2026-09-29');
    });

    test('Max-Clicks: der zweite Klick ueberspringt die Zielwoche -> max-clicks (und hasEvents rechts)', async () => {
      // View KW 38 (14.09.), Ziel KW 40 (28.09.), Delta +2 -> zwei Klicks erlaubt.
      // Klick 1 (+7 Tage) wirkt (advanced, 21.09.; Label nennt die adjazente
      // Woche -> Freigabe). Klick 2 springt mit +14 Tagen auf 05.10. — das
      // Vorzeichen passt zur Richtung, also bleibt die Klassifikation
      // 'advanced' (kein overshoot): die Schleife klickt das Limit voll aus und
      // meldet ehrlich 'max-clicks'. Ohne Events wird zusaetzlich die rechte
      // Seite von `hasEvents || (await hasEventElements())` ausgewertet (6507).
      const cal = buildCalendar({
        displayedMonday: '2026-09-14',
        nextClickJumps: [7, 14],
        readableNavLabels: true
      });
      const res = await warpTime(500, () => run(cal, '2026-09-28', '2026-10-04'));
      assert.deepEqual(cal.state.clicks, ['next', 'next'], 'genau zwei Klicks, dann Limit');
      assert.equal(res.status, 'error');
      assert.equal(res.diagnostics.abortReason, 'max-clicks',
        'ehrliches Klick-Limit, keine Daten der falschen Woche');
      assert.equal(res.renderedWeek.startDate, '2026-10-05',
        'der uebersprungene Stand wird am Header verifiziert gemeldet');
    });

    test('Label-Konflikt: der next-Button nennt eine fremde Woche -> kein Klick, nach Fernsprung too-far', async () => {
      // View KW 39 (21.09.), Ziel KW 40 (28.09.). Der next-Button wirbt FEST mit
      // "14 September – 20 September, 2026" — weder Zielwoche noch erwartete
      // Adjazente (28.09.) -> die Label-Verriegelung verweigert den Klick und
      // leitet die aktuelle Woche aus dem Label ab (impliedCurrent 07.09. !=
      // Header 21.09. -> labelHeaderConflict, 6458). Die Schleife uebernimmt die
      // Label-Woche (07.09.) -> Delta +3 -> Fernsprung (bewegt nichts, die View
      // bleibt 21.09.) -> Iteration 3: derselbe Konflikt -> Iteration 4:
      // farJumpDone -> 'too-far'. Es wurde NIE geklickt. Das Label-Format ist
      // die Header-Form ("14 September – 20 September, 2026") — parseWeekHeaderText
      // kennt sie (EN-Tages-zuerst-Muster); readableNavLabels macht das
      // aria-label ueber locator.getAttribute fuer den Klickpfad lesbar.
      const cal = buildCalendar({
        displayedMonday: '2026-09-21',
        nextLabelWeek: '2026-09-14',
        readableNavLabels: true
      });
      const res = await warpTime(500, () => run(cal, '2026-09-28', '2026-10-04'));
      assert.deepEqual(cal.state.clicks, [], 'der Label-Konflikt verbietet den Klick');
      assert.equal(res.status, 'error');
      assert.equal(res.diagnostics.abortReason, 'too-far',
        'drei Wochen nach der Label-Korrektur entfernt und der Fernsprung hat nichts bewegt');
      const jump = (res.diagnostics.navAttempts || []).find((a) => a.kind === 'startdate-far-jump');
      assert.ok(jump, 'der Fernsprung-Versuch ist protokolliert');
      assert.equal(jump.weekBefore, '2026-09-21');
      assert.equal(jump.weekAfter, '2026-09-21', 'der Fernsprung hat die View nicht bewegt');
      assert.equal(jump.movedView, false);
    });
  });
});
