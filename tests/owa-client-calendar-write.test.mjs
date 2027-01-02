import { test, describe, beforeEach, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import { OwaClient } from '../src/owa.js';
import { browserManager } from '../src/browser.js';

// Batch 4 der Outlook-Coverage-Kampagne: Calendar-Schreibpfade
// (navigateCalendarToWeekContaining, openCalendarEventByQuery,
// deleteCalendarEvent, eventStillInWeekView, updateCalendarEvent).
//
// navigate-Tests fahren den ECHTEN readRenderedCalendarWeek-Pfad ueber ein
// Mini-DOM (Matcher uebernommen aus tests/week-header-source.test.mjs);
// alle anderen Methoden laufen ueber Handle-/Selektor-Routing + gestubte
// Nachbar-Methoden (openCalendarEventByQuery, eventStillInWeekView,
// navigateCalendarToWeekContaining).

// ---------------------------------------------------------------------------
// Mini-DOM (Selector-Matcher + NODE/docOf) — 1:1 aus week-header-source
// ---------------------------------------------------------------------------
function simpleMatches(el, sel) {
  const s = String(sel).trim();
  if (!s) return false;
  if (s === '*') return true;
  const parts = s.match(/^([a-zA-Z][\w-]*)?((?:\[[^\]]*\])*)$/);
  if (!parts) return false;
  const [, tag, attrBlock] = parts;
  if (tag && String(el.tagName || '').toLowerCase() !== tag.toLowerCase()) return false;
  const attrRe = /\[([\w-]+)\s*(\*=|=)?\s*"([^"]*)"\s*(i)?\]/g;
  let m;
  while ((m = attrRe.exec(attrBlock || '')) !== null) {
    const [, name, op, value, ci] = m;
    const actual = el.getAttribute ? el.getAttribute(name) : null;
    if (actual == null) return false;
    const hay = ci ? String(actual).toLowerCase() : String(actual);
    const nee = ci ? value.toLowerCase() : value;
    if (op === '*=') { if (hay.indexOf(nee) < 0) return false; }
    else if (hay !== nee) return false;
  }
  return true;
}

function selectorMatches(el, sel) {
  const alternatives = String(sel).split(',').map((s) => s.trim()).filter(Boolean);
  for (const alt of alternatives) {
    const chain = alt.split(/\s+/).map((s) => s.trim());
    let node = el;
    let i = chain.length - 1;
    if (!simpleMatches(el, chain[i])) continue;
    i--;
    node = el.parent || null;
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

const NODE = (over = {}) => ({
  tagName: over.tag || 'DIV',
  parent: over.parent || null,
  attrs: over.attrs || {},
  innerText: over.text || '',
  get textContent() { return this.innerText; },
  offsetParent: over.offsetParent === undefined ? {} : over.offsetParent,
  getBoundingClientRect: () => over.rect || { x: 0, y: 0, left: 0, top: 0, width: 300, height: 40 },
  getAttribute(name) {
    if (name === 'class') return over.className || this.attrs.class || null;
    if (name === 'id') return over.id || null;
    return this.attrs[name] !== undefined ? this.attrs[name] : null;
  }
});

const docOf = (nodes) => ({
  querySelectorAll: (sel) => nodes.filter((el) => selectorMatches(el, sel)),
  querySelector: (sel) => nodes.find((el) => selectorMatches(el, sel)) || null,
  body: { innerText: nodes.map((n) => n.innerText).join('\n') }
});

// ---------------------------------------------------------------------------
// Async-sicherer Global-Setter (Lesson aus Batch 2a: Promise.finally, nicht
// try/finally synchron — sonst restorert vor Ende des async Koerpers)
// ---------------------------------------------------------------------------
function withDoc({ document: doc, window: win }, fn) {
  const prevDoc = globalThis.document;
  const prevWin = globalThis.window;
  globalThis.document = doc;
  globalThis.window = win;
  const result = (async () => fn())();
  return result.finally(() => {
    if (prevDoc === undefined) delete globalThis.document; else globalThis.document = prevDoc;
    if (prevWin === undefined) delete globalThis.window; else globalThis.window = prevWin;
  });
}

const WIN_FAKE = { getComputedStyle: () => ({ display: 'block', visibility: 'visible', position: 'static' }) };

// ---------------------------------------------------------------------------
// Fake-Page: goto/url/waitForTimeout/waitForSelector/evaluate/keyboard/locator
// ---------------------------------------------------------------------------
function makePage({ url = 'https://outlook.office.com/calendar/view/week?startdate=2026-09-28', waitForSelector, evaluate, locator, goto } = {}) {
  const page = {
    gotos: [],
    pressedKeys: [],
    _url: url,
    url: () => page._url,
    isClosed: () => false,
    goto: async (u) => { page.gotos.push(u); if (goto) return goto(u, page); },
    waitForTimeout: async () => {},
    waitForSelector: async (sel, opts) => (waitForSelector ? waitForSelector(sel, opts) : null),
    evaluate: async (fn, ...args) => (evaluate ? evaluate(fn, ...args) : fn(...args)),
    keyboard: {
      press: async (k) => { page.pressedKeys.push(k); },
      type: async () => {},
      insertText: async () => {}
    },
    locator: (sel) => (locator ? locator(sel, page) : { first: () => ({ async waitFor() {}, async click() {}, async dblclick() {} }) })
  };
  return page;
}

// Locator-Kette: page.locator(sel) -> {first, filter} -> {waitFor, click, dblclick}
// Behavior pro Selektor ueber einen Router-Marker im beh-Objekt zurueckgegeben.
function makeLocatorRouter(router) {
  const behaves = [];
  const locator = (sel) => {
    const beh = router(sel) || {};
    behaves.push(beh);
    const loc = {
      async waitFor() { if (beh.waitForFail) throw new Error('locator timeout'); },
      async click() { beh.clicks = (beh.clicks || 0) + 1; if (beh.clickFail) throw new Error('locator click timeout'); if (typeof beh.on === 'function') beh.on(); },
      async dblclick() { beh.dblclicks = (beh.dblclicks || 0) + 1; if (beh.dblclickFail) throw new Error('locator dblclick timeout'); },
      // Playwright-Semantik: Element beim Aufruf auflösen; Default null wie
      // das fruehere Werfen-ins-Catch (labelText null -> nicht parsebar).
      async getAttribute(name) {
        if (typeof beh.onGetAttribute === 'function') return beh.onGetAttribute(name);
        return name === 'aria-label' && beh.ariaLabel !== undefined ? beh.ariaLabel : null;
      }
    };
    const chain = { first: () => loc, filter: () => chain };
    return chain;
  };
  return { locator, behaves };
}

function makeHandle({ click, fill } = {}) {
  const h = {
    _clicks: 0,
    _filled: [],
    async click() { h._clicks++; if (click) return click(); },
    async fill(v) { h._filled.push(v); if (fill) return fill(v); },
    async getAttribute() { return null; }
  };
  return h;
}

// browserManager-Stubs mit sauberem Restore (Prototype-Methoden -> delete)
let stubState = null;
beforeEach(() => {
  stubState = {
    ensure: Object.prototype.hasOwnProperty.call(browserManager, 'ensureContext'),
    ensureOrig: browserManager.ensureContext,
    getPage: Object.prototype.hasOwnProperty.call(browserManager, 'getPage'),
    getPageOrig: browserManager.getPage
  };
});
afterEach(() => {
  if (stubState.ensure) browserManager.ensureContext = stubState.ensureOrig;
  else delete browserManager.ensureContext;
  if (stubState.getPage) browserManager.getPage = stubState.getPageOrig;
  else delete browserManager.getPage;
});

function stubEnsure(page) {
  browserManager.ensureContext = async () => ({ page });
}
function stubGetPage(page) {
  browserManager.getPage = () => page;
}

// Date.now-Vorspuler fuer echte Zeitfenster in der Navigate-Pruefschleife.
// msPerCall steuert, wie hart das 40s-Budget der Navigate-Schleife belastet
// wird (Klickpfad-Tests brauchen 500/2000 statt 1000 fuer saubere Weichen).
function withFastClock(fn, msPerCall = 1000) {
  const realNow = Date.now;
  let t = realNow();
  Date.now = () => (t += msPerCall);
  const result = (async () => fn())();
  return result.finally(() => { Date.now = realNow; });
}

const WEEK_HEADER_TARGET = '28 September – 4 October, 2026, Jump to a specific date or date range.';
const WEEK_HEADER_WRONG = '21–27 September, 2026, Jump to a specific date or date range.';

function weekNodes(headerText) {
  const banner = NODE({ tag: 'DIV', attrs: { role: 'banner' } });
  const headerBtn = NODE({ tag: 'BUTTON', parent: banner, attrs: { 'aria-label': headerText } });
  return [banner, headerBtn];
}

// ===========================================================================
describe('navigateCalendarToWeekContaining', () => {
  test('ungueltiges dateIso -> Throw vor jedem Page-Zugriff', async () => {
    const client = new OwaClient('test-realm.invalid');
    let gotoCalls = 0;
    const page = makePage({ goto: async () => { gotoCalls++; } });
    await assert.rejects(
      () => client.navigateCalendarToWeekContaining(page, 'schmarrn'),
      /ISO-Datum/
    );
    assert.equal(gotoCalls, 0);
  });

  test('Kalender-Tab unerreichbar -> zwei Goto-Versuche, dann ehrlicher Throw', async () => {
    await withFastClock(async () => {
      const page = makePage({ url: 'https://outlook.office.com/mail/inbox' });
      const client = new OwaClient('test-realm.invalid');
      await assert.rejects(
        () => client.navigateCalendarToWeekContaining(page, '2026-09-30'),
        (e) => {
          assert.match(e.message, /Kalender-Tab konnte nicht erreicht werden/);
          assert.match(e.message, /Session abgelaufen|outlook_login/);
          return true;
        }
      );
      assert.equal(page.gotos.length, 2, 'optimizedUrl + provenUrl — genau zwei Versuche');
    });
  });

  test('optimierter Goto wirft -> proven URL erreicht Kalender und Zielwoche', async () => {
    await withDoc({ document: docOf(weekNodes(WEEK_HEADER_TARGET)), window: WIN_FAKE }, async () => {
      let gotoCalls = 0;
      const page = makePage({
        url: 'https://outlook.office.com/mail/inbox',
        goto: async (url, p) => {
          gotoCalls++;
          if (gotoCalls === 1) throw new Error('optimized URL failed');
          p._url = url;
        }
      });
      const client = new OwaClient(null);

      const res = await client.navigateCalendarToWeekContaining(page, '2026-09-30');
      assert.equal(gotoCalls, 2, 'proven URL muss nach dem optimierten Navigationsfehler folgen');
      assert.equal(page.gotos[1], 'https://outlook.office.com/calendar/view/week');
      assert.equal(res.mondayIso, '2026-09-28');
      assert.equal(res.clicks, 0);
    });
  });

  test('Zielwoche bereits gerendert -> sofortiger Return ohne Klicks', async () => {
    await withDoc({ document: docOf(weekNodes(WEEK_HEADER_TARGET)), window: WIN_FAKE }, async () => {
      const page = makePage();
      const client = new OwaClient('test-realm.invalid');
      const res = await client.navigateCalendarToWeekContaining(page, '2026-09-30');
      assert.equal(res.mondayIso, '2026-09-28');
      assert.equal(res.clicks, 0);
      assert.equal(res.rendered.startDate, '2026-09-28');
      assert.equal(res.rendered.endDate, '2026-10-04');
    });
  });

  test('falsche Woche + keine Nav-Buttons -> Loop-Abbruch, Final-Read weicht ab -> Throw', async () => {
    await withDoc({ document: docOf(weekNodes(WEEK_HEADER_WRONG)), window: WIN_FAKE }, async () => {
      const { locator } = makeLocatorRouter(() => ({ waitForFail: true }));
      const page = makePage({
        url: 'https://outlook.office.com/calendar/view/week?startdate=2026-09-21',
        locator
      });
      const client = new OwaClient('test-realm.invalid');
      await assert.rejects(
        () => client.navigateCalendarToWeekContaining(page, '2026-09-30'),
        (e) => {
          assert.match(e.message, /Zielwoche 2026-09-28 konnte nicht erreicht werden/);
          assert.match(e.message, /nach 0 Klicks/);
          return true;
        }
      );
      assert.equal(page.gotos.length, 1, 'nur der initiale Goto (Url ok), kein Recovery-Goto');
    });
  });
});

// ===========================================================================
// Cluster B4: Klickpfad-Verzweigungen von navigateCalendarToWeekContaining
// (falsy URL-Ketten, MAX_CLICKS, overshoot/unverified/reached-Guards,
// viewNotReady-Re-Guard, afterClick-Poll-Erschoepfung). Live-DOM ueber
// liveDoc(state): Header-Text und Blanking sind vom Klickpfad veränderbar.
// ===========================================================================
describe('navigateCalendarToWeekContaining: Klickpfad-Verzweigungen (B4)', () => {
  const MONTHS_EN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  // Kompaktes Wochen-Header-Format wie in week-navigation.test.mjs belegt
  // ('21–27 September, 2026, Jump to ...'); monatsuebergreifend ausgeschrieben.
  function weekHeader(startIso) {
    const s = new Date(startIso + 'T00:00:00');
    const e = new Date(s.getTime() + 6 * 86400000);
    const range = s.getMonth() === e.getMonth()
      ? `${s.getDate()}\u2013${e.getDate()} ${MONTHS_EN[e.getMonth()]}, ${e.getFullYear()}`
      : `${s.getDate()} ${MONTHS_EN[s.getMonth()]} \u2013 ${e.getDate()} ${MONTHS_EN[e.getMonth()]}, ${e.getFullYear()}`;
    return `${range}, Jump to a specific date or date range.`;
  }
  // Live-Dokument: liest state bei JEDEM querySelectorAll/querySelector —
  // der Klickpfad kann Header-Text tauschen oder das DOM "blanken".
  function liveDoc(state) {
    const nodes = () => (state.blank ? [] : weekNodes(state.headerText));
    return {
      querySelectorAll: (sel) => docOf(nodes()).querySelectorAll(sel),
      querySelector: (sel) => docOf(nodes()).querySelector(sel),
      get body() { return { innerText: state.blank ? '' : state.headerText }; }
    };
  }
  const NEXT_WEEK_SEL = /aria-label\*="Nächste Woche"/i;
  const CAL_URL = 'https://outlook.office.com/calendar/view/week';

  test('falsy page.url() ueber beide Goto-Pfade -> Throw nennt "unbekannt"', async () => {
    await withFastClock(async () => {
      const page = makePage({ url: '' });
      const client = new OwaClient('test-realm.invalid');
      await assert.rejects(
        () => client.navigateCalendarToWeekContaining(page, '2026-09-30'),
        (e) => {
          assert.match(e.message, /Kalender-Tab konnte nicht erreicht werden/);
          assert.match(e.message, /URL: unbekannt/);
          return true;
        }
      );
      assert.equal(page.gotos.length, 2, 'optimizedUrl + provenUrl — genau zwei Versuche');
    });
  });

  test('Header gar nicht lesbar -> Abbruch bei fehlendem startDate, Throw nennt "unbekannt"', async () => {
    await withDoc({ document: docOf([]), window: WIN_FAKE }, async () => {
      const page = makePage();
      const client = new OwaClient('test-realm.invalid');
      await assert.rejects(
        () => client.navigateCalendarToWeekContaining(page, '2026-09-30'),
        (e) => {
          assert.match(e.message, /Zielwoche 2026-09-28 konnte nicht erreicht werden/);
          assert.match(e.message, /unbekannt nach 0 Klicks/);
          return true;
        }
      );
    });
  });

  test('vier Klicks ohne Ziel -> MAX_CLICKS-Abbruch, Throw nennt "nach 4 Klicks"', async () => {
    await withFastClock(async () => {
      const state = { headerText: weekHeader('2026-09-21'), blank: false };
      const weeks = ['2026-09-21', '2026-09-28', '2026-10-05', '2026-10-12', '2026-10-19'];
      let wi = 0;
      let clickCount = 0;
      const { locator } = makeLocatorRouter((sel) => {
        if (NEXT_WEEK_SEL.test(sel)) {
          return { on: () => { clickCount++; wi = Math.min(wi + 1, weeks.length - 1); state.headerText = weekHeader(weeks[wi]); } };
        }
        return {};
      });
      const page = makePage({ url: CAL_URL, locator });
      const client = new OwaClient('test-realm.invalid');
      await withDoc({ document: liveDoc(state), window: WIN_FAKE }, async () => {
        await assert.rejects(
          () => client.navigateCalendarToWeekContaining(page, '2026-12-16'),
          (e) => {
            assert.match(e.message, /Zielwoche 2026-12-14 konnte nicht erreicht werden/);
            assert.match(e.message, /nach 4 Klicks/);
            return true;
          }
        );
      });
      assert.equal(clickCount, 4, 'MAX_CLICKS=4 — genau vier Klicks (Header 09-21 -> 10-19)');
    }, 500);
  });

  test('Klick bewegt in Gegenrichtung -> overshoot-Throw mit gerenderter Woche', async () => {
    await withFastClock(async () => {
      const state = { headerText: weekHeader('2026-09-21'), blank: false };
      const { locator } = makeLocatorRouter((sel) => {
        if (NEXT_WEEK_SEL.test(sel)) {
          return { on: () => { state.headerText = weekHeader('2026-09-14'); } };
        }
        return {};
      });
      const page = makePage({ url: CAL_URL, locator });
      const client = new OwaClient('test-realm.invalid');
      await withDoc({ document: liveDoc(state), window: WIN_FAKE }, async () => {
        await assert.rejects(
          () => client.navigateCalendarToWeekContaining(page, '2026-09-30'),
          (e) => {
            assert.match(e.message, /überschossen die Zielwoche 2026-09-28/);
            assert.match(e.message, /gerendert: 2026-09-14/);
            return true;
          }
        );
      });
    }, 500);
  });

  test('Header bricht nach dem Erst-Read weg -> viewNotReady-Re-Guard, Budget-Abbruch', async () => {
    await withFastClock(async () => {
      const state = { headerText: weekHeader('2026-09-21'), blank: false };
      let evalCount = 0;
      const page = makePage({
        url: CAL_URL,
        evaluate: async (fn, ...args) => {
          evalCount++;
          if (evalCount >= 2) state.blank = true;
          return fn(...args);
        }
      });
      const client = new OwaClient('test-realm.invalid');
      await withDoc({ document: liveDoc(state), window: WIN_FAKE }, async () => {
        await assert.rejects(
          () => client.navigateCalendarToWeekContaining(page, '2026-09-30'),
          (e) => {
            assert.match(e.message, /Zielwoche 2026-09-28 konnte nicht erreicht werden/);
            assert.match(e.message, /unbekannt nach 0 Klicks/);
            return true;
          }
        );
      });
      assert.ok(evalCount >= 2, 'Erst-Read datierbar, alle Folge-Lesen leer');
    }, 2000);
  });

  test('Klick macht Header unlesbar -> afterClick-Poll erschoepft, unverified-Abbruch', async () => {
    // Warp 900ms/Call: der Poll betritt die While-Schleife zweimal —
    // Durchlauf 1 liegt 800ms unter der Deadline (deckt den
    // waitForTimeout-Zweig), Durchlauf 2 reisst sie (deckt den Inner-Break).
    await withFastClock(async () => {
      const state = { headerText: weekHeader('2026-09-21'), blank: false };
      const { locator } = makeLocatorRouter((sel) => {
        if (NEXT_WEEK_SEL.test(sel)) {
          return { on: () => { state.blank = true; } };
        }
        return {};
      });
      const page = makePage({ url: CAL_URL, locator });
      const client = new OwaClient('test-realm.invalid');
      await withDoc({ document: liveDoc(state), window: WIN_FAKE }, async () => {
        await assert.rejects(
          () => client.navigateCalendarToWeekContaining(page, '2026-09-30'),
          (e) => {
            assert.match(e.message, /Zielwoche 2026-09-28 konnte nicht erreicht werden/);
            assert.match(e.message, /unbekannt nach 0 Klicks/);
            return true;
          }
        );
      });
    }, 900);
  });

  test('Klick erreicht Zielwoche -> Final-Read-Return (Zweig targetReached)', async () => {
    await withFastClock(async () => {
      const state = { headerText: weekHeader('2026-09-21'), blank: false };
      const { locator } = makeLocatorRouter((sel) => {
        if (NEXT_WEEK_SEL.test(sel)) {
          return { on: () => { state.headerText = weekHeader('2026-09-28'); } };
        }
        return {};
      });
      const page = makePage({ url: CAL_URL, locator });
      const client = new OwaClient('test-realm.invalid');
      let res;
      await withDoc({ document: liveDoc(state), window: WIN_FAKE }, async () => {
        res = await client.navigateCalendarToWeekContaining(page, '2026-09-30');
      });
      assert.equal(res.mondayIso, '2026-09-28');
      assert.equal(res.rendered.startDate, '2026-09-28');
      assert.equal(res.rendered.endDate, '2026-10-04');
      // Der Zähler wird erst im Fortsetzungs-Zweig hochgezählt — 'reached'
      // bricht vorher ueber targetReached ab; Ist-Semantik wie im Code.
      assert.equal(res.clicks, 0);
    }, 500);
  });

  test('fremdes Label-Wochen -> Konflikt-Guard: label-abgeleitete Woche ersetzt stale Header-Read', async () => {
    await withFastClock(async () => {
      const state = { headerText: weekHeader('2026-09-21'), blank: false };
      let clickCount = 0;
      let labelReads = 0;
      // Label nennt 14–20 September: fremd zu Header-Stand 09-21 UND Ziel 09-28
      // -> Konflikt-Guard; impliedCurrent 09-07 wird zum neuen Render-Stand.
      // Im Folgedurchlauf ist dasselbe Label adjazent zu 09-07 -> Klick landet
      // auf 09-28 (Zielwoche). Ohne den Guard waere das Label nur 1x gelesen
      // worden (Sofort-Klick) — labelReads===2 beweist den Re-Guard-Durchlauf.
      const { locator } = makeLocatorRouter((sel) => {
        if (NEXT_WEEK_SEL.test(sel)) {
          return {
            ariaLabel: 'Go to next week 14\u201320 September, 2026',
            on: () => { clickCount++; state.headerText = weekHeader('2026-09-28'); },
            onGetAttribute: (name) => { if (name === 'aria-label') labelReads++; return 'Go to next week 14\u201320 September, 2026'; }
          };
        }
        return {};
      });
      const page = makePage({ url: CAL_URL, locator });
      const client = new OwaClient('test-realm.invalid');
      let res;
      await withDoc({ document: liveDoc(state), window: WIN_FAKE }, async () => {
        res = await client.navigateCalendarToWeekContaining(page, '2026-09-30');
      });
      assert.equal(res.mondayIso, '2026-09-28');
      assert.equal(res.rendered.startDate, '2026-09-28');
      assert.equal(clickCount, 1, 'Konflikt-Durchlauf klickt nicht — genau ein Klick im Folgedurchlauf');
      assert.equal(labelReads, 2, 'Label wurde in zwei Durchlaeufern gelesen (Konflikt + Adjazent)');
    }, 500);
  });
});

// ===========================================================================
describe('openCalendarEventByQuery', () => {
  test('leerer Query -> Throw VOR ensureContext', async () => {
    const client = new OwaClient('test-realm.invalid');
    let ensureCalls = 0;
    browserManager.ensureContext = async () => { ensureCalls++; return { page: makePage() }; };
    for (const bad of ['', '   ', null]) {
      await assert.rejects(() => client.openCalendarEventByQuery(bad), /query.*erforderlich/i);
    }
    assert.equal(ensureCalls, 0);
  });

  test('Happy-Pfad ohne date: Substring-Locator dblclick -> Detailtext aus Dialog-Pane', async () => {
    await withDoc({ document: { querySelector: (sel) => ({ innerText: 'Event-Details: Projekt-Termin' }), querySelectorAll: () => [], body: { innerText: '' } }, window: WIN_FAKE }, async () => {
      const { locator, behaves } = makeLocatorRouter((sel) => {
        if (/aria-label\*=/.test(sel)) return {};            // Substring-Locator klappt
        return { waitForFail: true };
      });
      const page = makePage({ locator });
      stubEnsure(page);
      const client = new OwaClient('test-realm.invalid');

      const res = await client.openCalendarEventByQuery('Projekt-Termin');

      assert.equal(res.page, page);
      assert.equal(res.titleMatched, 'Projekt-Termin');
      assert.equal(res.detailText, 'Event-Details: Projekt-Termin');
      assert.ok(behaves.some((b) => b.dblclicks === 1), 'echter dblclick auf den Event-Chip');
      assert.ok(page.gotos.length === 1 && /calendar\/view\/week/.test(page.gotos[0]));
    });
  });

  test('Substring-Laenft ins Leere -> Prefix-Fallback (aria-label^=) dblclick', async () => {
    await withDoc({ document: { querySelector: () => ({ innerText: 'x' }), querySelectorAll: () => [], body: { innerText: '' } }, window: WIN_FAKE }, async () => {
      const { locator, behaves } = makeLocatorRouter((sel) => {
        if (/aria-label\*=/.test(sel)) return { waitForFail: true };   // Substring scheitert
        if (/aria-label\^=/.test(sel)) return {};                       // Prefix klappt
        return { waitForFail: true };
      });
      const page = makePage({ locator });
      stubEnsure(page);
      const client = new OwaClient('test-realm.invalid');

      const res = await client.openCalendarEventByQuery('Projekt');

      assert.equal(res.titleMatched, 'Projekt');
      const dbl = behaves.filter((b) => b.dblclicks === 1);
      assert.equal(dbl.length, 1, 'genau der Prefix-Locator wurde gedoubleclickt');
    });
  });

  test('beide Locator-Pfade scheitern -> Throw mit Wochen-Hinweis (ohne date)', async () => {
    await withDoc({ document: { querySelector: () => null, querySelectorAll: () => [], body: { innerText: '' } }, window: WIN_FAKE }, async () => {
      const { locator } = makeLocatorRouter(() => ({ waitForFail: true }));
      const page = makePage({ locator });
      stubEnsure(page);
      const client = new OwaClient('test-realm.invalid');
      await assert.rejects(
        () => client.openCalendarEventByQuery('NichtDa'),
        (e) => {
          assert.match(e.message, /Kein Kalender-Event für Suchbegriff "NichtDa"/);
          assert.match(e.message, /AKTUELLEN Woche/);
          return true;
        }
      );
    });
  });

  test('mit date -> navigiert zuerst zur Zielwoche (Stub-Aufruf)', async () => {
    await withDoc({ document: { querySelector: () => ({ innerText: 'x' }), querySelectorAll: () => [], body: { innerText: '' } }, window: WIN_FAKE }, async () => {
      const { locator } = makeLocatorRouter(() => ({}));
      const page = makePage({ locator });
      stubEnsure(page);
      const client = new OwaClient('test-realm.invalid');
      const navCalls = [];
      client.navigateCalendarToWeekContaining = async (p, d) => { navCalls.push({ p, d }); return { mondayIso: d }; };

      await client.openCalendarEventByQuery('Termin', { date: '2027-01-13' });

      assert.equal(navCalls.length, 1);
      assert.equal(navCalls[0].p, page);
      assert.equal(navCalls[0].d, '2027-01-13');
      assert.equal(page.gotos.length, 0, 'bei date-Guid gibt es KEINEN separaten Wochen-Goto');
    });
  });
});

// ===========================================================================
describe('deleteCalendarEvent', () => {
  test('weder query noch id -> Throw, Event wird nicht geoeffnet', async () => {
    const page = makePage();
    stubEnsure(page);
    const client = new OwaClient('test-realm.invalid');
    let openCalls = 0;
    client.openCalendarEventByQuery = async () => { openCalls++; };
    await assert.rejects(
      () => client.deleteCalendarEvent({}),
      /query.*oder.*id.*erforderlich/i
    );
    assert.equal(openCalls, 0);
  });

  test('Delete-Button direkt + Verifikation "weg" -> success:true verifiziert', async () => {
    await withDoc({ document: { querySelectorAll: () => [], querySelector: () => null, body: { innerText: '' } }, window: WIN_FAKE }, async () => {
      const { locator, behaves } = makeLocatorRouter((sel) => {
        if (/aria-label="Delete"|aria-label\^?="Delete"/.test(sel) || /role="button"\]\[aria-label="Delete"/.test(sel)) return {};
        return { waitForFail: true };
      });
      const page = makePage({ locator });
      stubEnsure(page);
      const client = new OwaClient('test-realm.invalid');
      client.openCalendarEventByQuery = async () => ({ page, titleMatched: 'q', detailText: '' });
      client.eventStillInWeekView = async () => false;

      const res = await client.deleteCalendarEvent({ query: 'Projekt-Termin' });

      assert.equal(res.success, true);
      assert.equal(res.verified, true);
      assert.equal(res.query, 'Projekt-Termin');
      assert.ok(behaves.some((b) => b.clicks === 1), 'Delete-Button wurde echt geklickt');
      assert.match(res.message, /wurde gelöscht \(per Wochenansicht verifiziert\)/);
    });
  });

  test('kein Delete-Button -> success:false, KEINE Wochen-Verifikation ausgelöst', async () => {
    await withDoc({ document: { querySelectorAll: () => [], querySelector: () => null, body: { innerText: '' } }, window: WIN_FAKE }, async () => {
      const { locator } = makeLocatorRouter(() => ({ waitForFail: true }));
      const page = makePage({ locator });
      stubEnsure(page);
      const client = new OwaClient('test-realm.invalid');
      client.openCalendarEventByQuery = async () => ({ page });
      let stillCalls = 0;
      client.eventStillInWeekView = async () => { stillCalls++; return false; };

      const res = await client.deleteCalendarEvent({ id: 'cid-9' });

      assert.equal(res.success, false);
      assert.equal(res.query, 'cid-9');
      assert.equal(stillCalls, 0, 'ohne Loeschen wird nicht verifiziert');
      assert.match(res.message, /Löschen-Button für "cid-9" nicht gefunden/);
    });
  });

  test('Event bleibt in der Woche -> success:false mit WARNUNG (STILL)', async () => {
    await withDoc({ document: { querySelectorAll: () => [], querySelector: () => null, body: { innerText: '' } }, window: WIN_FAKE }, async () => {
      const { locator } = makeLocatorRouter(() => ({}));
      const page = makePage({ locator });
      stubEnsure(page);
      const client = new OwaClient('test-realm.invalid');
      client.openCalendarEventByQuery = async () => ({ page });
      client.eventStillInWeekView = async () => true;

      const res = await client.deleteCalendarEvent({ query: 'Projekt-Termin', date: '2027-01-13' });

      assert.equal(res.success, false);
      assert.equal(res.verified, false);
      assert.equal(res.date, '2027-01-13');
      assert.match(res.message, /WARNUNG/);
      assert.match(res.message, /STILL im Kalender vorhanden/);
    });
  });

  test('Bestaetigungsdialog: kuertzer "Loeschen"-Button wird geklickt (nicht Serie/Abbrechen)', async () => {
    await withDoc({
      document: {
        querySelectorAll: (sel) => {
          if (/alertdialog|"dialog"/.test(sel)) {
            const btnDel = { innerText: 'Löschen', getAttribute: () => null, _clicked: false, click() { btnDel._clicked = true; } };
            const btnSeries = { innerText: 'Serie löschen', getAttribute: () => null, _clicked: false, click() { btnSeries._clicked = true; } };
            const btnCancel = { innerText: 'Abbrechen', getAttribute: () => null, _clicked: false, click() { btnCancel._clicked = true; } };
            const dialog = {
              innerText: 'Sind sie sicher, dass Sie das Event löschen?',
              querySelectorAll: () => [btnSeries, btnCancel, btnDel]
            };
            makePage._confirmBtns = { btnDel, btnSeries, btnCancel };
            return [dialog];
          }
          return [];
        },
        querySelector: () => null,
        body: { innerText: '' }
      },
      window: WIN_FAKE
    }, async () => {
      const { locator, behaves } = makeLocatorRouter(() => ({}));
      const page = makePage({ locator });
      stubEnsure(page);
      const client = new OwaClient('test-realm.invalid');
      client.openCalendarEventByQuery = async () => ({ page });
      client.eventStillInWeekView = async () => false;

      const res = await client.deleteCalendarEvent({ query: 'Projekt-Termin' });

      const { btnDel, btnSeries, btnCancel } = makePage._confirmBtns;
      assert.equal(btnDel._clicked, true, 'kuerzester exakter Loeschen-Button');
      assert.equal(btnSeries._clicked, false, 'Serie löschen ist ausgeschlossen');
      assert.equal(btnCancel._clicked, false);
      assert.equal(res.success, true);
    });
  });
});

// ===========================================================================
describe('eventStillInWeekView', () => {
  const weekEl = (label) => ({
    getAttribute: (a) => (a === 'aria-label' ? label : null)
  });

  test('Event gefunden, verschwindet beim Re-Poll -> false (nachweislich weg)', async () => {
    let evalCount = 0;
    await withDoc({
      document: {
        querySelectorAll: (sel) => (/role="button"\]\[aria-label\]/.test(sel)
          ? [weekEl('Projekt-Termin, 10:00 to 11:00, Monday, January 11, 2027')]
          : [])
      },
      window: WIN_FAKE
    }, async () => {
      const page = makePage({
        evaluate: async (fn, arg) => {
          evalCount++;
          // Erster Read: gefunden; Re-Polls: weg (der echte Callback wuerde
          // dann das jetzt leere DOM sehen)
          return evalCount === 1 ? true : false;
        }
      });
      stubGetPage(page);
      const client = new OwaClient('test-realm.invalid');

      const res = await client.eventStillInWeekView('Projekt-Termin');

      assert.equal(res, false);
      assert.equal(evalCount, 2, 'Initial-Read + ein Re-Poll');
      assert.equal(page.gotos.length, 1, 'ohne date: direkte Wochenansicht');
    });
  });

  test('Event stabil gefunden (2 Re-Polls) -> true', async () => {
    let evalCount = 0;
    await withDoc({
      document: {
        querySelectorAll: () => [weekEl('Projekt-Termin, 10:00 to 11:00')]
      },
      window: WIN_FAKE
    }, async () => {
      const page = makePage({
        evaluate: async (fn, arg) => { evalCount++; return fn(arg); }
      });
      stubGetPage(page);
      const client = new OwaClient('test-realm.invalid');

      const res = await client.eventStillInWeekView('Projekt-Termin');

      assert.equal(res, true);
      assert.equal(evalCount, 3, 'Initial-Read + genau 2 Re-Polls (Stabilitaet)');
    });
  });

  test('Navigation wirft -> Ehrlichkeits-Garantie: true (nicht verifizierbar)', async () => {
    const page = makePage();
    stubGetPage(page);
    const client = new OwaClient('test-realm.invalid');
    client.navigateCalendarToWeekContaining = async () => { throw new Error('Woche unerreichbar'); };

    const res = await client.eventStillInWeekView('X', '2027-01-13');

    assert.equal(res, true, 'bei Navigations-Fehler darf nie "weg" behauptet werden');
  });

  test('Page geschlossen -> ensureContext-Fallback, lastPage gesetzt', async () => {
    await withDoc({
      document: { querySelectorAll: () => [], querySelector: () => null, body: { innerText: '' } },
      window: WIN_FAKE
    }, async () => {
      const freshPage = makePage();
      const closedPage = { isClosed: () => true };
      let ensureCalls = 0;
      browserManager.getPage = () => closedPage;
      browserManager.ensureContext = async () => { ensureCalls++; return { page: freshPage }; };
      const client = new OwaClient('test-realm.invalid');

      const res = await client.eventStillInWeekView('Weg');

      assert.equal(ensureCalls, 1);
      assert.equal(client.getLastPage(), freshPage);
      assert.equal(res, false, 'leere Wochenansicht -> nachweislich weg');
    });
  });
});

// ===========================================================================
describe('updateCalendarEvent', () => {
  test('weder query noch id -> Throw, kein Oeffnen', async () => {
    stubEnsure(makePage());
    const client = new OwaClient('test-realm.invalid');
    let openCalls = 0;
    client.openCalendarEventByQuery = async () => { openCalls++; };
    await assert.rejects(
      () => client.updateCalendarEvent({ subject: 'S' }),
      /query.*oder.*id.*erforderlich/i
    );
    assert.equal(openCalls, 0);
  });

  test('Happy-Pfad: Titel + Body gefüllt, Control+s, neuer Titel verifiziert', async () => {
    const titleInput = makeHandle();
    const bodyEditor = makeHandle();
    const page = makePage({
      waitForSelector: async (sel) => {
        if (/input\[.*(?:Titel|Title|Betreff|Subject|Add a title|Add title)/i.test(sel)) return titleInput;
        if (/(?:Description|Beschreibung|Notes|Notizen).*textbox|textbox.*(?:Description|Beschreibung|Notes|Notizen)|contenteditable="true"\]\[aria-label\*="body"/i.test(sel)) return bodyEditor;
        return null;
      }
    });
    stubEnsure(page);
    const client = new OwaClient('test-realm.invalid');
    client.openCalendarEventByQuery = async () => ({ page });
    client.eventStillInWeekView = async () => true;

    const res = await client.updateCalendarEvent({
      query: 'Alter Titel',
      subject: 'Neuer Titel',
      body: 'Neue Beschreibung'
    });

    assert.equal(res.success, true);
    assert.equal(res.verified, true);
    assert.deepEqual(titleInput._filled, ['Neuer Titel']);
    assert.deepEqual(bodyEditor._filled, ['Neue Beschreibung']);
    assert.ok(page.pressedKeys.includes('Control+s'));
    assert.match(res.message, /wurde aktualisiert und gespeichert/);
  });

  test('neuer Titel nach dem Speichern unsichtbar -> success:false + WARNUNG', async () => {
    const titleInput = makeHandle();
    const page = makePage({ waitForSelector: async (sel) => (/Titel/i.test(sel) ? titleInput : null) });
    stubEnsure(page);
    const client = new OwaClient('test-realm.invalid');
    client.openCalendarEventByQuery = async () => ({ page });
    client.eventStillInWeekView = async () => false;

    const res = await client.updateCalendarEvent({ query: 'Alter Titel', subject: 'Neuer Titel' });

    assert.equal(res.success, false);
    assert.equal(res.verified, false);
    assert.match(res.message, /WARNUNG/);
    assert.match(res.message, /NICHT im Kalender sichtbar/);
  });

  test('nur Body (kein subject) -> verified null, success true, Titel wird nicht angefragt', async () => {
    let titleQueries = 0;
    const bodyEditor = makeHandle();
    const page = makePage({
      waitForSelector: async (sel) => {
        if (/Titel/i.test(sel)) { titleQueries++; return makeHandle(); }
        if (/body|Description|Beschreibung/i.test(sel)) return bodyEditor;
        return null;
      }
    });
    stubEnsure(page);
    const client = new OwaClient('test-realm.invalid');
    client.openCalendarEventByQuery = async () => ({ page });
    let stillCalls = 0;
    client.eventStillInWeekView = async () => { stillCalls++; return true; };

    const res = await client.updateCalendarEvent({ query: 'Termin', body: 'Nur Beschreibung' });

    assert.equal(titleQueries, 0, 'ohne subject wird das Titel-Feld gar nicht gesucht');
    assert.equal(stillCalls, 0, 'ohne subject-Aenderung gibt es keine Titel-Verifikation');
    assert.equal(res.verified, null);
    assert.equal(res.success, true);
    assert.deepEqual(bodyEditor._filled, ['Nur Beschreibung']);
    assert.ok(page.pressedKeys.includes('Control+s'));
  });
});

// ===========================================================================
// BATCH 7b: getCalendarEvent — Read-Wrapper um openCalendarEventByQuery.
// openCalendarEventByQuery hat ein eigenes describe (Validierung/Click/
// Detail-Text); hier wird der WRAPPER-Vertrag geprueft: Validierung,
// Delegate-Delegation, Ergebnis-Assembly, Fehlerdurchreichen.
// ===========================================================================
describe('getCalendarEvent (Batch 7b)', () => {
  test('query fehlt/leer/falscher Typ -> Throw, Delegate wird nicht gerufen', async () => {
    const client = new OwaClient('test-realm.invalid');
    let openCalls = 0;
    client.openCalendarEventByQuery = async () => { openCalls++; };
    await assert.rejects(() => client.getCalendarEvent({}), /query.*erforderlich/i);
    await assert.rejects(() => client.getCalendarEvent({ query: '   ' }), /erforderlich/i);
    await assert.rejects(() => client.getCalendarEvent({ query: 42 }), /erforderlich/i);
    assert.equal(openCalls, 0, 'Validierung greift VOR der Delegation');
  });

  test('Erfolg: Delegate-Ergebnis wird assemblyt (status/query/date/titleMatched/detailText/note)', async () => {
    const page = makePage();
    const client = new OwaClient('test-realm.invalid');
    const calls = [];
    client.openCalendarEventByQuery = async (q, opts) => {
      calls.push({ q, date: opts && opts.date });
      return { page, titleMatched: q, detailText: 'Ort: Raum 5, 14:00' };
    };
    const res = await client.getCalendarEvent({ query: 'Projekt-Termin', date: '2026-09-30' });
    assert.equal(res.status, 'ok');
    assert.equal(res.calendar, 'Firmenkalender (Outlook Web)');
    assert.equal(res.query, 'Projekt-Termin');
    assert.equal(res.date, '2026-09-30');
    assert.equal(res.titleMatched, 'Projekt-Termin');
    assert.equal(res.detailText, 'Ort: Raum 5, 14:00');
    assert.match(res.note, /READ-ONLY/);
    assert.deepEqual(calls, [{ q: 'Projekt-Termin', date: '2026-09-30' }]);
  });

  test('date weglassen -> date:null im Ergebnis, Delegate bekommt date:null', async () => {
    const page = makePage();
    const client = new OwaClient('test-realm.invalid');
    client.openCalendarEventByQuery = async (q, opts) => ({
      page, titleMatched: q, detailText: opts.date === null ? 'ok-null' : 'FALSCHES date'
    });
    const res = await client.getCalendarEvent({ query: 'Standup' });
    assert.equal(res.date, null);
    assert.equal(res.detailText, 'ok-null');
  });

  test('Delegate-Fehler (Event nicht gefunden) wird durchgereicht', async () => {
    const client = new OwaClient('test-realm.invalid');
    client.openCalendarEventByQuery = async () => {
      throw new Error('Kein Kalender-Event für Suchbegriff "X" gefunden');
    };
    await assert.rejects(() => client.getCalendarEvent({ query: 'X' }), /Kein Kalender-Event/);
  });
});
