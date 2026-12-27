import { test, describe, beforeEach, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import { OwaClient } from '../src/owa.js';
import { browserManager } from '../src/browser.js';

// Batch 2b der Outlook-Coverage-Kampagne: OwaClient.createCalendarEvent.
// Harness analog tests/owa-client-compose.test.mjs, erweitert um die im
// Kalender-Editor noetigen DOM-Teile (createDocumentFragment/createElement,
// document.body fuer den Draft-Check, keyboard.type, locator, waitForLoadState).

// --- Fake-DOM: nur das, was die createCalendarEvent-Callbacks brauchen -----
function withFakeDom({ bodyText = '' } = {}, fn) {
  const prevDoc = globalThis.document;
  const prevWin = globalThis.window;
  globalThis.document = {
    body: { innerText: bodyText },
    createRange: () => ({
      selectNodeContents() {}, collapse() {}, setStart() {}, setEnd() {}
    }),
    createDocumentFragment: () => {
      const frag = { _nodes: [], appendChild(n) { frag._nodes.push(n); } };
      return frag;
    },
    createElement: (tag) => ({
      tagName: String(tag).toUpperCase(),
      textContent: '',
      _children: [],
      appendChild(n) { this._children.push(n); }
    })
  };
  globalThis.window = {
    getSelection: () => ({ removeAllRanges() {}, addRange() {} })
  };
  const result = (async () => fn())();
  return result.finally(() => {
    if (prevDoc === undefined) delete globalThis.document;
    else globalThis.document = prevDoc;
    if (prevWin === undefined) delete globalThis.window;
    else globalThis.window = prevWin;
  });
}

// --- Fake-Page mit Interaktions-Tracking ------------------------------------
function makePage({ waitForSelector, $ = async () => null, locator, waitForLoadState } = {}) {
  const page = {
    gotos: [],
    pressedKeys: [],
    typedTexts: [],
    insertedTexts: [],
    url: () => 'https://outlook.office.com/calendar/view/week',
    goto: async (u) => { page.gotos.push(u); },
    waitForTimeout: async () => {},
    waitForLoadState: async (s) => {
      page.loadStates = page.loadStates || [];
      page.loadStates.push(s);
      if (waitForLoadState) return waitForLoadState(s);
    },
    waitForSelector: async (sel, opts) => (waitForSelector ? waitForSelector(sel, opts) : null),
    $: async (sel) => $(sel),
    evaluate: async (fn, ...args) => fn(...args),
    locator: (sel) => (locator ? locator(sel) : { first: () => ({ count: async () => 0 }) }),
    keyboard: {
      insertText: async (t) => { page.insertedTexts.push(t); },
      type: async (t) => { page.typedTexts.push(t); },
      press: async (k) => { page.pressedKeys.push(k); }
    }
  };
  return page;
}

function makeHandle({ click, fill, getAttribute, evaluate } = {}) {
  const h = {
    _clicks: 0,
    _filled: [],
    async click() { h._clicks++; if (click) return click(); },
    async fill(v) { h._filled.push(v); if (fill) return fill(v); },
    async getAttribute(a) { return getAttribute ? getAttribute(a) : null; },
    async evaluate(fn, ...args) { return evaluate ? evaluate(fn, ...args) : fn(...args); }
  };
  return h;
}

// Selektor-Klassifikation fuer waitForSelector-Overrides (Teiltreffer genügen)
function selKind(sel) {
  const s = String(sel);
  if (/input\[aria-label\*="Titel"|placeholder\*="Add a title"/i.test(s)) return 'title';
  if (/role="textbox".*(Description|Beschreibung|Notes|Notizen|body)/i.test(s)) return 'body';
  if (/Invite required attendees|Erforderliche Teilnehmer|Invite attendees|placeholder\*="Invite"/i.test(s)) return 'attendees';
  if (/Optionale Teilnehmer|Optional attendees|placeholder\*="Optionale/i.test(s)) return 'optional';
  if (/button\[aria-label\*="Teilnehmer"|button\[aria-label\*="attendees"\]|role="button"\]\[aria-label\*="Teilnehmer"/i.test(s)) return 'expand';
  if (/role="switch".*Teams|checkbox.*Teams|Teams-Besprechung|Teams meeting/i.test(s)) return 'teams';
  if (/aria-label="Senden"|aria-label="Send"|aria-label\^="Send/i.test(s)) return 'send';
  return 'other';
}

let ensureStubHadOwn = false;
let ensureStubOrig = null;
let ctxStubHadOwn = false;
let ctxStubOrig = null;
beforeEach(() => {
  ensureStubHadOwn = Object.prototype.hasOwnProperty.call(browserManager, 'ensureContext');
  ensureStubOrig = browserManager.ensureContext;
  ctxStubHadOwn = Object.prototype.hasOwnProperty.call(browserManager, 'getContext');
  ctxStubOrig = browserManager.getContext;
  browserManager.getContext = () => null;
});
afterEach(() => {
  if (ensureStubHadOwn) browserManager.ensureContext = ensureStubOrig;
  else delete browserManager.ensureContext;
  if (ctxStubHadOwn) browserManager.getContext = ctxStubOrig;
  else delete browserManager.getContext;
});

function stubEnsureContext(page) {
  browserManager.ensureContext = async () => ({ page });
}

const BASE_ARGS = {
  subject: 'Projekt-Termin',
  start: '2027-01-11T10:00:00',
  end: '2027-01-11T11:00:00'
};

describe('OwaClient createCalendarEvent: Validierung & Basis-Speichern', () => {
  test('subject/start/end fehlen -> Throw VOR ensureContext', async () => {
    const client = new OwaClient('test-realm.invalid');
    let ensureCalls = 0;
    browserManager.ensureContext = async () => { ensureCalls++; return { page: makePage() }; };
    await assert.rejects(
      () => client.createCalendarEvent({ ...BASE_ARGS, subject: '  ' }),
      /subject.*erforderlich/i
    );
    await assert.rejects(
      () => client.createCalendarEvent({ subject: 'S', end: '2027-01-11T11:00:00' }),
      /start.*end.*erforderlich/i
    );
    assert.equal(ensureCalls, 0, 'Validierung muss vor ensureContext erfolgen');
  });

  test('ohne Teilnehmer: Titel filling + Control+s, ehrliche Meldung', async () => {
    await withFakeDom({}, async () => {
      const title = makeHandle();
      const page = makePage({
        waitForSelector: async (sel) => (selKind(sel) === 'title' ? title : null)
      });
      stubEnsureContext(page);
      const client = new OwaClient('test-realm.invalid');

      const res = await client.createCalendarEvent(BASE_ARGS);

      assert.equal(res.success, true);
      assert.equal(res.sendMethod, 'draft-saved');
      assert.equal(res.sent, false);
      assert.equal(res.teamsMeetingSet, false);
      assert.deepEqual(title._filled, ['Projekt-Termin']);
      assert.ok(title._clicks >= 1);
      assert.ok(page.pressedKeys.includes('Control+s'));
      assert.ok(page.gotos.length === 1 && /calendar/.test(page.gotos[0]), 'Kalender-Compose-URL wird aufgerufen');
      assert.match(res.message, /gespeichert \(busy\)/);
      assert.equal(client.getLastPage(), page);
    });
  });

  test('Titel-Feld fehlt nicht zwingend: ohne Titel-Input kein Crash, Speichern trotzdem', async () => {
    await withFakeDom({}, async () => {
      const page = makePage({ waitForSelector: async () => null });
      stubEnsureContext(page);
      const client = new OwaClient('test-realm.invalid');
      const res = await client.createCalendarEvent(BASE_ARGS);
      assert.equal(res.success, true);
      assert.equal(res.sendMethod, 'draft-saved');
    });
  });

  test('Body: Fragment-Aufbau + input/change-Events im Description-Editor', async () => {
    await withFakeDom({}, async () => {
      const dispatched = [];
      const bodyEl = {
        firstChild: null,
        _fragments: [],
        async click() {},
        insertBefore(frag) { bodyEl._fragments.push(frag); },
        dispatchEvent(ev) { dispatched.push(ev.type); }
      };
      const bodyHandle = makeHandle({
        evaluate: async (fn, text) => fn(bodyEl, text)
      });
      const page = makePage({
        waitForSelector: async (sel) => (selKind(sel) === 'body' ? bodyHandle : null)
      });
      stubEnsureContext(page);
      const client = new OwaClient('test-realm.invalid');

      const res = await client.createCalendarEvent({ ...BASE_ARGS, body: 'Zeile 1\n\nZeile 3' });

      assert.equal(res.success, true);
      assert.equal(bodyEl._fragments.length, 1, 'exakt ein DocumentFragment wird inserted');
      // 3 Zeilen -> 3 <p>-Knoten (leere Zeile -> <br>-Kind)
      const frag = bodyEl._fragments[0];
      assert.equal(frag._nodes.length, 3);
      assert.equal(frag._nodes[0].textContent, 'Zeile 1');
      assert.equal(frag._nodes[1]._children.length, 1, 'leere Zeile bekommt <br>');
      assert.equal(frag._nodes[1]._children[0].tagName, 'BR');
      assert.equal(frag._nodes[2].textContent, 'Zeile 3');
      assert.deepEqual(dispatched, ['input', 'change']);
    });
  });
});

describe('OwaClient createCalendarEvent: Teilnehmer, Teams & Sende-Kaskade', () => {
  test('Teilnehmer + Send-Button -> sent:true per button, attendeesAdded zaehlt', async () => {
    await withFakeDom({}, async () => {
      const title = makeHandle();
      const attendeesInput = makeHandle();
      const sendBtn = makeHandle();
      const page = makePage({
        waitForSelector: async (sel) => {
          const k = selKind(sel);
          if (k === 'title') return title;
          if (k === 'attendees') return attendeesInput;
          if (k === 'send') return sendBtn;
          return null;
        }
      });
      stubEnsureContext(page);
      const client = new OwaClient('test-realm.invalid');

      const res = await client.createCalendarEvent({
        ...BASE_ARGS,
        attendees: ['a@example.de', 'b@example.de']
      });

      assert.equal(res.success, true);
      assert.equal(res.sent, true);
      assert.equal(res.sendMethod, 'button');
      assert.equal(res.attendeesAdded, 2);
      assert.deepEqual(page.typedTexts, ['a@example.de', 'b@example.de']);
      assert.ok(page.pressedKeys.filter((k) => k === 'Enter').length === 2);
      assert.ok(sendBtn._clicks >= 1);
      assert.match(res.message, /VERSENDET/);
      assert.match(res.message, /Teilnehmer: 2\/2/);
    });
  });

  test('Sende-Button fehlt, locator findet nichts -> Control+Enter, kein Draft -> ctrl+enter', async () => {
    await withFakeDom({ bodyText: 'Gesendet-Header' }, async () => {
      const attendeesInput = makeHandle();
      const page = makePage({
        waitForSelector: async (sel) => (selKind(sel) === 'attendees' ? attendeesInput : null),
        locator: () => ({ first: () => ({ count: async () => 0 }) })
      });
      stubEnsureContext(page);
      const client = new OwaClient('test-realm.invalid');

      const res = await client.createCalendarEvent({ ...BASE_ARGS, attendees: ['a@example.de'] });

      assert.equal(res.sent, true);
      assert.equal(res.sendMethod, 'ctrl+enter');
      assert.ok(page.pressedKeys.includes('Control+Enter'));
      assert.match(res.message, /VERSENDET/);
    });
  });

  test('Control+Enter bleibt im Draft -> Control+s Fallback, sendMethod draft-saved', async () => {
    await withFakeDom({ bodyText: '[Draft] Projekt-Termin' }, async () => {
      const attendeesInput = makeHandle();
      const page = makePage({
        waitForSelector: async (sel) => (selKind(sel) === 'attendees' ? attendeesInput : null),
        locator: () => ({ first: () => ({ count: async () => 0 }) })
      });
      stubEnsureContext(page);
      const client = new OwaClient('test-realm.invalid');

      const res = await client.createCalendarEvent({ ...BASE_ARGS, attendees: ['a@example.de'] });

      assert.equal(res.sent, false);
      assert.equal(res.sendMethod, 'draft-saved');
      assert.ok(page.pressedKeys.includes('Control+Enter'));
      assert.ok(page.pressedKeys.includes('Control+s'));
      assert.match(res.message, /NICHT versendet \(nur Entwurf\)/);
    });
  });

  test('Optionale Teilnehmer: Feld erst nach Aufklappen sichtbar -> Expand-Klick + Input', async () => {
    await withFakeDom({}, async () => {
      let optionalVisible = false;
      const expandBtn = makeHandle();
      const optionalInput = makeHandle();
      const page = makePage({
        waitForSelector: async (sel, opts) => {
          const k = selKind(sel);
          if (k === 'expand') return expandBtn;
          if (k === 'optional') {
            // Erst nur nach dem Expand-Klick "sichtbar"
            return optionalVisible ? optionalInput : null;
          }
          return null;
        }
      });
      expandBtn._onClickRecord = () => { optionalVisible = true; };
      const origClick = expandBtn.click.bind(expandBtn);
      expandBtn.click = async () => { await origClick(); optionalVisible = true; };
      stubEnsureContext(page);
      const client = new OwaClient('test-realm.invalid');

      const res = await client.createCalendarEvent({
        ...BASE_ARGS,
        attendees: ['a@example.de'],
        optional_attendees: ['o@example.de']
      });

      assert.equal(res.success, true);
      assert.equal(res.optionalAttendeesAdded, 1);
      assert.ok(expandBtn._clicks >= 1, 'Expand-Button wurde geklickt');
      assert.ok(page.typedTexts.includes('o@example.de'));
      assert.match(res.message, /optional: 1\/1/);
    });
  });

  test('Teams-Besprechung: Toggle aria-checked=false -> Klick, true -> kein Klick', async () => {
    await withFakeDom({}, async () => {
      const mk = (checked) => {
        const toggle = makeHandle({ getAttribute: async (a) => (a === 'aria-checked' ? checked : null) });
        const page = makePage({
          waitForSelector: async (sel) => (selKind(sel) === 'teams' ? toggle : null)
        });
        stubEnsureContext(page);
        return { toggle, page };
      };

      const client = new OwaClient('test-realm.invalid');

      const off = mk('false');
      client.getPage = async () => off.page;
      stubEnsureContext(off.page);
      const resOff = await client.createCalendarEvent({ ...BASE_ARGS, teams_meeting: true });
      assert.equal(resOff.teamsMeetingSet, true);
      assert.ok(off.toggle._clicks === 1, 'Toggle wird bei aria-checked=false geklickt');

      const on = mk('true');
      stubEnsureContext(on.page);
      const resOn = await client.createCalendarEvent({ ...BASE_ARGS, teams_meeting: true });
      assert.equal(resOn.teamsMeetingSet, true);
      assert.ok(on.toggle._clicks === 0, 'Bei aria-checked=true wird NICHT erneut geklickt');
    });
  });

  test('Kalender-DeepLink oeffnet neuen Tab -> Wechsel auf letzte Page + waitForLoadState', async () => {
    await withFakeDom({}, async () => {
      const title = makeHandle();
      const firstPage = makePage();
      const newPage = makePage({ waitForSelector: async (sel) => (selKind(sel) === 'title' ? title : null) });
      let ctxCalls = 0;
      browserManager.getContext = () => ({
        pages: () => (ctxCalls++ === 0 ? [firstPage] : [firstPage, newPage])
      });
      stubEnsureContext(firstPage);
      const client = new OwaClient('test-realm.invalid');

      const res = await client.createCalendarEvent(BASE_ARGS);

      assert.equal(res.success, true);
      assert.equal(client.getLastPage(), newPage, 'lastPage muss auf den neuen Tab zeigen');
      assert.deepEqual(newPage.loadStates, ['domcontentloaded']);
      assert.ok(title._filled.length === 1, 'Titel wird auf dem NEUEN Tab gefüllt');
    });
  });
});