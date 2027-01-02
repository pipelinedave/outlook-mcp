import { test, describe, beforeEach, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { OwaClient, isOnInbox } from '../src/owa.js';
import { browserManager } from '../src/browser.js';

// Lightweight fake DOM element for running page.evaluate callbacks offline
function makeEl({
  tagName = 'DIV',
  attrs = {},
  innerText = '',
  textContent = null,
  innerHTML = '',
  children = [],
  rect = { width: 200, height: 120 },
  scrollHeight = 1000,
  clientHeight = 300,
  overflowY = 'auto',
  onClick = null,
  classList = []
} = {}) {
  const el = {
    tagName,
    attrs: { ...attrs },
    innerText,
    textContent: textContent !== null ? textContent : innerText,
    innerHTML,
    children: [],
    parentElement: null,
    scrollTop: 0,
    scrollHeight,
    clientHeight,
    _overflowY: overflowY,
    classList: {
      contains: (c) => classList.includes(c)
    },
    getAttribute(name) {
      return Object.prototype.hasOwnProperty.call(this.attrs, name) ? this.attrs[name] : null;
    },
    getBoundingClientRect() {
      return rect;
    },
    click() {
      this._clicked = (this._clicked || 0) + 1;
      if (onClick) onClick(this);
    },
    contains(other) {
      let cur = other;
      while (cur) {
        if (cur === this) return true;
        cur = cur.parentElement;
      }
      return false;
    },
    querySelectorAll(sel) {
      return matchTree(this, sel, false);
    },
    querySelector(sel) {
      return matchTree(this, sel, false)[0] || null;
    }
  };
  for (const ch of children) {
    ch.parentElement = el;
    el.children.push(ch);
  }
  return el;
}

function matchSingleSelector(el, sel) {
  const s = sel.trim();
  if (!s) return false;
  if (s === '*') return true;
  // Support descendant combinator (split spaces outside [...])
  const parts = [];
  let curPart = '';
  let inBracket = 0;
  for (const ch of s) {
    if (ch === '[') inBracket++;
    else if (ch === ']') inBracket = Math.max(0, inBracket - 1);
    if (/\s/.test(ch) && inBracket === 0) {
      if (curPart) { parts.push(curPart); curPart = ''; }
    } else {
      curPart += ch;
    }
  }
  if (curPart) parts.push(curPart);
  if (parts.length > 1) {
    const last = parts[parts.length - 1];
    if (!matchSimple(el, last)) return false;
    let cur = el.parentElement;
    let idx = parts.length - 2;
    while (cur && idx >= 0) {
      if (matchSimple(cur, parts[idx])) idx--;
      cur = cur.parentElement;
    }
    return idx < 0;
  }
  return matchSimple(el, s);
}

function matchSimple(el, token) {
  let rest = token;
  // Leading tag
  const tagMatch = rest.match(/^([a-zA-Z0-9]+)/);
  if (tagMatch) {
    if (el.tagName.toLowerCase() !== tagMatch[1].toLowerCase()) return false;
    rest = rest.slice(tagMatch[0].length);
  }
  while (rest.length > 0) {
    if (rest.startsWith('#')) {
      const m = rest.match(/^#([a-zA-Z0-9_-]+)/);
      if (!m) return false;
      if (el.getAttribute('id') !== m[1]) return false;
      rest = rest.slice(m[0].length);
    } else if (rest.startsWith('.')) {
      const m = rest.match(/^\.([a-zA-Z0-9_-]+)/);
      if (!m) return false;
      if (!el.classList.contains(m[1])) return false;
      rest = rest.slice(m[0].length);
    } else if (rest.startsWith('[')) {
      const end = rest.indexOf(']');
      if (end < 0) return false;
      const inside = rest.slice(1, end).trim();
      rest = rest.slice(end + 1);
      const eq = inside.match(/^([a-zA-Z0-9_-]+)\s*(\*=|\^=|=)\s*"([^"]*)"(\s+i)?$/);
      if (eq) {
        const [, attr, op, val, ci] = eq;
        const actual = el.getAttribute(attr);
        if (actual === null) return false;
        const a = ci ? actual.toLowerCase() : actual;
        const v = ci ? val.toLowerCase() : val;
        if (op === '=' && a !== v) return false;
        if (op === '*=' && !a.includes(v)) return false;
        if (op === '^=' && !a.startsWith(v)) return false;
      } else {
        if (el.getAttribute(inside) === null) return false;
      }
    } else {
      return false;
    }
  }
  return true;
}

function matchTree(root, selectorList, includeSelf = false) {
  const selectors = selectorList.split(',').map((s) => s.trim()).filter(Boolean);
  const out = [];
  const walk = (node, check) => {
    if (check && selectors.some((s) => matchSingleSelector(node, s))) {
      out.push(node);
    }
    for (const ch of node.children || []) walk(ch, true);
  };
  walk(root, includeSelf);
  return out;
}

async function withFakeDom(root, fn) {
  const prevDoc = globalThis.document;
  const prevStyle = globalThis.getComputedStyle;
  const prevNav = globalThis.navigator;
  globalThis.document = {
    body: root,
    querySelector: (sel) => matchTree(root, sel, true)[0] || null,
    querySelectorAll: (sel) => matchTree(root, sel, true)
  };
  globalThis.getComputedStyle = (el) => ({ overflowY: el._overflowY || 'visible' });
  try {
    return await fn();
  } finally {
    if (prevDoc === undefined) delete globalThis.document;
    else globalThis.document = prevDoc;
    if (prevStyle === undefined) delete globalThis.getComputedStyle;
    else globalThis.getComputedStyle = prevStyle;
    if (prevNav !== undefined) Object.defineProperty(globalThis, 'navigator', { value: prevNav, configurable: true, writable: true });
  }
}

function makeBasePage(overrides = {}) {
  let currentUrl = overrides.initialUrl || 'https://outlook.office.com/mail/inbox';
  const gotos = [];
  const pressedKeys = [];
  const insertedTexts = [];
  const page = {
    gotos,
    pressedKeys,
    insertedTexts,
    url: () => currentUrl,
    setUrl: (u) => { currentUrl = u; },
    title: async () => overrides.title ?? 'Mail - Outlook',
    goto: async (u, opts) => {
      gotos.push({ url: u, opts });
      currentUrl = u;
    },
    waitForTimeout: async () => {},
    waitForSelector: async (sel, opts) => (overrides.waitForSelector ? overrides.waitForSelector(sel, opts) : null),
    $$: async (sel) => (overrides.$$ ? overrides.$$(sel) : []),
    $: async (sel) => (overrides.$ ? overrides.$(sel) : null),
    evaluate: async (fn, ...args) => (overrides.evaluate ? overrides.evaluate(fn, ...args) : fn(...args)),
    evaluateHandle: async (fn, ...args) => (overrides.evaluateHandle ? overrides.evaluateHandle(fn, ...args) : fn(...args)),
    waitForEvent: async (ev, opts) => (overrides.waitForEvent ? overrides.waitForEvent(ev, opts) : null),
    locator: (sel) => (overrides.locator ? overrides.locator(sel) : {
      first: () => ({ count: async () => 0, click: async () => {} })
    }),
    keyboard: {
      insertText: async (t) => {
        insertedTexts.push(t);
        if (overrides.insertText) return overrides.insertText(t);
      },
      press: async (k) => {
        pressedKeys.push(k);
        if (overrides.keyPress) return overrides.keyPress(k);
      },
      type: async () => {}
    },
    ...overrides.extra
  };
  return page;
}

describe('OwaClient core: setRealm, getPage, detectActiveMailbox, checkStatus', () => {
  let origEnsureContext;
  let origClose;

  beforeEach(() => {
    origEnsureContext = browserManager.ensureContext;
    origClose = browserManager.close;
  });

  afterEach(() => {
    browserManager.ensureContext = origEnsureContext;
    browserManager.close = origClose;
  });

  test('setRealm updates only on truthy realm; getPage navigates only when off-outlook', async () => {
    const client = new OwaClient('d-velop.de');
    client.setRealm('');
    assert.equal(client.realm, 'd-velop.de');
    client.setRealm('adesso.de');
    assert.equal(client.realm, 'adesso.de');

    const page = makeBasePage({ initialUrl: 'about:blank' });
    browserManager.ensureContext = async () => ({ page });

    const p1 = await client.getPage(true);
    assert.strictEqual(p1, page);
    assert.strictEqual(client.getLastPage(), page);
    assert.equal(page.gotos.length, 1);
    assert.equal(page.gotos[0].url, 'https://outlook.office.com/mail/?realm=adesso.de');

    // Already on outlook -> no second goto
    await client.getPage(true);
    assert.equal(page.gotos.length, 1);

    // Without realm -> plain URL
    const noRealmClient = new OwaClient('');
    const p2 = makeBasePage({ initialUrl: 'about:blank' });
    browserManager.ensureContext = async () => ({ page: p2 });
    await noRealmClient.getPage(true);
    assert.equal(p2.gotos[0].url, 'https://outlook.office.com/mail/');
  });

  test('detectActiveMailbox cascades mail-view -> calendar-header -> tab-title -> unknown', async () => {
    const client = new OwaClient('d-velop.de');

    // 1) mail-view via DOM
    const mailDom = makeEl({
      children: [
        makeEl({
          attrs: { 'data-tid': 'account' },
          children: [makeEl({ tagName: 'BUTTON', attrs: { 'aria-label': 'Account manager for david@d-velop.de' } })]
        }),
        makeEl({ attrs: { role: 'banner' }, innerText: 'Header david@d-velop.de' })
      ]
    });
    client.lastPage = makeBasePage();
    await withFakeDom(mailDom, async () => {
      const res = await client.detectActiveMailbox();
      assert.equal(res.source, 'mail-view');
      assert.ok(res.hints.some((h) => h.includes('david@d-velop.de')));
    });

    // 2) calendar-header when mail-view throws/empty
    let evalCall = 0;
    const calDom = makeEl({
      children: [
        makeEl({
          attrs: { role: 'banner' },
          innerText: 'Banner alice@adesso.de',
          children: [
            makeEl({ attrs: { role: 'button', 'aria-label': 'Kontomanager alice@adesso.de' } })
          ]
        })
      ]
    });
    client.lastPage = makeBasePage({
      evaluate: async (fn) => {
        evalCall++;
        if (evalCall === 1) throw new Error('mail-view unavailable');
        return fn();
      }
    });
    await withFakeDom(calDom, async () => {
      const res = await client.detectActiveMailbox();
      assert.equal(res.source, 'calendar-header');
      assert.ok(res.hints.some((h) => h.includes('alice@adesso.de')));
    });

    // 3) tab-title fallback
    client.lastPage = makeBasePage({
      title: 'Posteingang - user@d-velop.de - Outlook',
      evaluate: async () => []
    });
    const res3 = await client.detectActiveMailbox();
    assert.equal(res3.source, 'tab-title');
    assert.deepEqual(res3.hints, ['user@d-velop.de']);

    // 4) unknown fallback
    client.lastPage = makeBasePage({
      title: 'Outlook',
      evaluate: async () => []
    });
    const res4 = await client.detectActiveMailbox();
    assert.equal(res4.source, 'unknown');
    assert.deepEqual(res4.hints, []);
  });

  test('detectActiveMailbox: Blankett-Zweige der evaluate-Hint-Ketten (5164/5169/5175/5176/5191/5202/5208/5212/5214)', async () => {
    const client = new OwaClient('d-velop.de');

    // Run A — mail-view-Callback: lbl-Kette via title (5164 edges 1),
    // forEach-txt via innerText (5169 edge 2) und leer (5169 edge 3),
    // Header mit leerem Text (5175 rechts + 5176 match||[] rechts).
    const domA = makeEl({
      children: [
        makeEl({
          attrs: { 'data-tid': 'account' },
          children: [makeEl({ tagName: 'BUTTON', attrs: { title: 'titel-only' } })]
        }),
        makeEl({ attrs: { 'data-tid': 'accountName' }, innerText: 'carol@d-velop.de' }),
        makeEl({ attrs: { 'data-account-name': '' } }),
        makeEl({ attrs: { role: 'banner' }, innerText: '' })
      ]
    });
    client.lastPage = makeBasePage();
    await withFakeDom(domA, async () => {
      const resA = await client.detectActiveMailbox();
      assert.equal(resA.source, 'mail-view', 'title-only Account-Button + accountName-Text');
      assert.ok(resA.hints.includes('titel-only'), 'lbl via title-Kette');
      assert.ok(resA.hints.includes('carol@d-velop.de'), 'txt via innerText-Kette');
    });

    // Run B — leerer Account-Button (lbl-Kette komplett leer, 5164 edge 3),
    // 2. evaluate wirft (5208 catch), title wirft (5214 catch) -> unknown.
    const domB = makeEl({
      children: [
        makeEl({
          attrs: { 'data-tid': 'account' },
          children: [makeEl({ tagName: 'BUTTON' })]
        })
      ]
    });
    let evalCallsB = 0;
    client.lastPage = {
      evaluate: async (fn) => {
        evalCallsB++;
        if (evalCallsB === 1) return fn();
        throw new Error('calendar-header unavailable');
      },
      title: async () => { throw new Error('title unavailable'); }
    };
    await withFakeDom(domB, async () => {
      const resB = await client.detectActiveMailbox();
      assert.equal(resB.source, 'unknown', 'alle drei Quellen leer/werfend -> unknown');
      assert.deepEqual(resB.hints, []);
      assert.equal(evalCallsB, 2, 'mail-view lief, calendar-header wurde versucht');
    });

    // Run C — calendar-header-Callback: [data-tid="account"]-Div ohne Labels
    // (5191-Kette komplett leer) + Banner-Span mit title (aria->title edge),
    // Banner-Text leer (5202 beide rechts). 1. evaluate wirft (mail-view aus).
    const domC = makeEl({
      children: [
        makeEl({ attrs: { 'data-tid': 'account' } }),
        makeEl({
          attrs: { role: 'banner' },
          innerText: '',
          children: [makeEl({ tagName: 'SPAN', attrs: { title: 'x@y.de' } })]
        })
      ]
    });
    let evalCallsC = 0;
    client.lastPage = {
      evaluate: async (fn) => {
        evalCallsC++;
        if (evalCallsC === 1) throw new Error('mail-view unavailable');
        return fn();
      },
      title: async () => 'Outlook'
    };
    await withFakeDom(domC, async () => {
      const resC = await client.detectActiveMailbox();
      assert.equal(resC.source, 'calendar-header', 'calHints ueber title-Span');
      assert.deepEqual(resC.hints, ['x@y.de'], 'leeres Label wird nicht gepusht');
    });

    // Run D — tab-title: title leer (5212 title||'' rechts + match||[] rechts).
    client.lastPage = {
      evaluate: async () => [],
      title: async () => ''
    };
    const resD = await client.detectActiveMailbox();
    assert.equal(resD.source, 'unknown', 'leerer Titel -> keine E-Mail-Hints');
    assert.deepEqual(resD.hints, []);
  });

  test('checkStatus handles login redirect, matched realm, mismatched realm, unknown, calendar, loading, and errors', async () => {
    const client = new OwaClient('d-velop.de');

    // Login redirect
    client.getPage = async () => makeBasePage({ initialUrl: 'https://login.microsoftonline.com/common' });
    const loginRes = await client.checkStatus();
    assert.equal(loginRes.authenticated, false);
    assert.match(loginRes.message, /outlook_login/);

    // Matching realm
    client.getPage = async () => makeBasePage({ initialUrl: 'https://outlook.office.com/mail/inbox', title: 'Outlook' });
    client.detectActiveMailbox = async () => ({ hints: ['david@d-velop.de'], source: 'mail-view' });
    const okRes = await client.checkStatus();
    assert.equal(okRes.authenticated, true);
    assert.equal(okRes.activeMailboxMatchesRealm, true);
    assert.match(okRes.message, /Mailbox passt zu d-velop.de/);

    // Mismatched realm
    client.detectActiveMailbox = async () => ({ hints: ['david@adesso.de'], source: 'mail-view' });
    const badRes = await client.checkStatus();
    assert.equal(badRes.authenticated, true);
    assert.equal(badRes.activeMailboxMatchesRealm, false);
    assert.match(badRes.message, /ACHTUNG/);

    // Unknown verification in calendar view
    client.getPage = async () => makeBasePage({ initialUrl: 'https://outlook.office.com/calendar/view/week', title: 'Calendar - Outlook' });
    client.detectActiveMailbox = async () => ({ hints: [], source: 'unknown' });
    const unkRes = await client.checkStatus();
    assert.equal(unkRes.authenticated, true);
    assert.equal(unkRes.activeMailboxMatchesRealm, null);
    assert.match(unkRes.message, /konnte nicht verifiziert werden/);

    // Not loaded yet
    client.getPage = async () => makeBasePage({ initialUrl: 'https://outlook.office.com/owa/', title: 'Loading...' });
    const loadRes = await client.checkStatus();
    assert.equal(loadRes.authenticated, false);
    assert.match(loadRes.message, /lädt noch/);

    // Exception path
    client.getPage = async () => { throw new Error('browser unavailable'); };
    const errRes = await client.checkStatus();
    assert.equal(errRes.authenticated, false);
    assert.equal(errRes.error, 'browser unavailable');
  });
});

describe('OwaClient _injectBodyText & _withReadRetry', () => {
  let origClose;
  beforeEach(() => { origClose = browserManager.close; });
  afterEach(() => { browserManager.close = origClose; });

  test('_injectBodyText succeeds via cdp-insertText, falls back to clipboard-paste, or returns null', async () => {
    const client = new OwaClient('d-velop.de');
    let editorText = '';
    const editor = { evaluate: async (fn) => fn({ innerText: editorText }) };

    // 1) CDP insertText succeeds
    const page1 = makeBasePage({
      insertText: async (t) => { editorText = t; }
    });
    const r1 = await client._injectBodyText(page1, editor, 'Hallo Welt, das ist ein Test.');
    assert.equal(r1.method, 'cdp-insertText');
    assert.equal(r1.match, 'exact');

    // 2) CDP fails -> clipboard-paste succeeds
    editorText = '';
    let clipboardBuf = '';
    const page2 = makeBasePage({
      insertText: async () => { throw new Error('insertText failed'); },
      evaluate: async (_fn, text) => { clipboardBuf = text; },
      keyPress: async (k) => { if (k === 'Control+v') editorText = clipboardBuf; }
    });
    const r2 = await client._injectBodyText(page2, editor, 'Zweiter Versuch per Clipboard.');
    assert.equal(r2.method, 'clipboard-paste');
    assert.equal(r2.match, 'exact');

    // 3) Both fail -> method: null
    editorText = '';
    const page3 = makeBasePage({
      insertText: async () => { editorText = ''; },
      evaluate: async () => { throw new Error('clipboard denied'); }
    });
    const r3 = await client._injectBodyText(page3, editor, 'Scheitert komplett.');
    assert.equal(r3.method, null);
    assert.equal(r3.match, 'none');
  });

  test('_withReadRetry retries transient errors, skips restart for message list error, and fails fast on non-transient', async () => {
    const client = new OwaClient('d-velop.de');
    let closeCount = 0;
    browserManager.close = async () => { closeCount++; };

    // Non-transient fails immediately without retry
    let calls = 0;
    await assert.rejects(
      () => client._withReadRetry('test_op', async () => { calls++; throw new Error('invalid parameter'); }, { retries: 2 }),
      /test_op \(nach 2 Restart-Retries\): invalid parameter/
    );
    assert.equal(calls, 1);
    assert.equal(closeCount, 0);

    // Transient message list error retries WITHOUT closing browser (fast!)
    let msgCalls = 0;
    const res = await client._withReadRetry('list_op', async () => {
      msgCalls++;
      if (msgCalls === 1) throw new Error('Waiting for message list timeout');
      return 'ok';
    }, { retries: 2 });
    assert.equal(res, 'ok');
    assert.equal(msgCalls, 2);
    assert.equal(closeCount, 0);

    // Transient target closed triggers browserManager.close and retries
    let targetCalls = 0;
    const res2 = await client._withReadRetry('close_op', async () => {
      targetCalls++;
      if (targetCalls === 1) throw new Error('Target page closed');
      return 'recovered';
    }, { retries: 1 });
    assert.equal(res2, 'recovered');
    assert.equal(closeCount, 1);
  });
});

describe('OwaClient search, list, folder, bulk, readEmailByConvId', () => {
  test('searchEmails navigates when off-mail, queries search box, and extracts rows', async () => {
    const client = new OwaClient('d-velop.de');
    const typed = [];
    const searchInput = {
      click: async () => {},
      fill: async () => {},
      type: async (q) => typed.push(q)
    };
    const dom = makeEl({
      children: [
        makeEl({ attrs: { 'data-convid': 'c1' }, innerText: 'Alice\nBetreff Eins\nPreview' }),
        makeEl({ attrs: { id: 'm2', role: 'option' }, innerText: 'Bob\nBetreff Zwei' }),
        makeEl({ attrs: { 'data-convid': 'c3' }, innerText: 'SingleLineIgnored' })
      ]
    });
    const page = makeBasePage({
      initialUrl: 'https://outlook.office.com/calendar/view/week',
      waitForSelector: async (sel) => (sel.includes('#topSearchInput') ? searchInput : true)
    });
    client.getPage = async () => page;

    await withFakeDom(dom, async () => {
      const res = await client.searchEmails('Rechnung', 5);
      assert.equal(page.gotos.length, 1);
      assert.deepEqual(typed, ['Rechnung']);
      assert.equal(res.count, 2);
      assert.equal(res.results[0].id, 'c1');
      assert.equal(res.results[1].id, 'm2');
    });

    // Missing search input throws
    const pageNoInput = makeBasePage({ waitForSelector: async () => null });
    client.getPage = async () => pageNoInput;
    await assert.rejects(() => client._searchEmailsInner('foo'), /Suchfeld/);
  });

  test('enumerateSent filters by to/query/date range and stops on stall', async () => {
    const client = new OwaClient('d-velop.de');
    const rows = [
      {
        getAttribute: async () => 's1',
        innerText: async () => 'alice@example.com\nProjekt Update\n15.10.2026'
      },
      {
        getAttribute: async () => 's2',
        innerText: async () => 'bob@example.com\nAndere Mail\n01.01.2025'
      }
    ];
    const scrollDom = makeEl({ attrs: { 'aria-label': 'Message list' }, scrollHeight: 800, clientHeight: 200, overflowY: 'auto' });
    const page = makeBasePage({
      $$: async () => rows
    });
    client.getPage = async () => page;
    client.navigateFolder = async () => ({ folder: 'sentitems', url: page.url() });

    await withFakeDom(scrollDom, async () => {
      const res = await client.enumerateSent({
        to: 'alice@example.com',
        query: 'Projekt',
        dateFrom: '2026-10-01',
        dateTo: '2026-10-31',
        maxScrolls: 20
      });
      assert.equal(res.folder, 'sentitems');
      assert.equal(res.count, 1);
      assert.equal(res.results[0].id, 's1');
    });
  });

  test('enumerateSent: Zeile nach dateTo -> continue; Viewport-Step + Stall-Break (Batch 7b)', async () => {
    // x1 liegt NACH dateTo (15.11. vs. 31.10.) -> inWindow false, aber
    // cmp(stopBefore) >= 0 -> continue (NICHT stopEarly). x2 hat eine
    // FREMDE Domain -> evidenceMatchesExpected false -> uebersprungen.
    // Beide Zeilen kommen nie in seen -> Stall zaehlt bis 15 -> Break.
    // Jeder Durchlauf fährt den Viewport-Step (scrollTop waechst).
    const client = new OwaClient('d-velop.de');
    const rows = [
      { getAttribute: async () => 'x1', innerText: async () => 'alice@firma.de\nSpaet\n15.11.2026' },
      { getAttribute: async () => 'x2', innerText: async () => 'bob@anderswo.de\nDrin\n15.10.2026' }
    ];
    const scrollDom = makeEl({ attrs: { 'aria-label': 'Message list' }, scrollHeight: 800, clientHeight: 200, overflowY: 'auto' });
    const page = makeBasePage({ $$: async () => rows });
    client.getPage = async () => page;
    client.navigateFolder = async () => ({ folder: 'sentitems' });

    await withFakeDom(scrollDom, async () => {
      const res = await client.enumerateSent({
        to: 'alice@firma.de',
        dateFrom: '2026-10-01',
        dateTo: '2026-10-31',
        maxScrolls: 20
      });
      assert.equal(res.folder, 'sentitems');
      assert.equal(res.count, 0, 'keine Zeile passt zum Filter');
      assert.deepEqual(res.results, []);
      assert.ok(scrollDom.scrollTop > 0, 'der Viewport-Step wurde wirklich gefahren (scrollTop waechst)');
    });
  });

  test('searchWithFallback handles primary hit, sentitems fallback hit, sentitems empty, and plain NOT FOUND', async () => {
    const client = new OwaClient('d-velop.de');

    // Primary hit
    client.searchEmails = async () => ({ query: 'foo', count: 1, results: [{ id: '1' }] });
    const r1 = await client.searchWithFallback('foo');
    assert.equal(r1.strategy, 'owa-search');
    assert.equal(r1.count, 1);

    // Primary throws + email in query -> sentitems fallback hit
    client.searchEmails = async () => { throw new Error('search boom'); };
    client.enumerateSent = async () => ({ folder: 'sentitems', count: 2, results: [{ id: 'a' }, { id: 'b' }] });
    const r2 = await client.searchWithFallback('alice@example.com', { limit: 1 });
    assert.equal(r2.strategy, 'sentitems-enumeration');
    assert.equal(r2.results.length, 1);

    // Sentitems fallback empty -> NOT FOUND
    client.enumerateSent = async () => ({ folder: 'sentitems', count: 0, results: [] });
    const r3 = await client.searchWithFallback('abc', { folder: 'sentitems', to: 'bob@example.com' });
    assert.equal(r3.count, 0);
    assert.match(r3.note, /NOT FOUND/);

    // Plain query empty without sentitems -> owa-search NOT FOUND
    client.searchEmails = async () => ({ query: 'xyz', count: 0, results: [] });
    const r4 = await client.searchWithFallback('xyz');
    assert.equal(r4.strategy, 'owa-search');
    assert.equal(r4.count, 0);
    assert.match(r4.note, /NOT FOUND/);
  });

  test('searchWithFallback: leerer Query + sentitems-Ordner/to-Steuerverzweige (Cluster B10)', async () => {
    const client = new OwaClient('d-velop.de');

    // Cluster B10 (2027-01-02): Records 8447 (query-Trim-Rechtsaste), 8462
    // (to||emailInQuery||undefined-Dritter-Operand), 8463 (Query-Filter-Ternary
    // innere Wahr-Seite), 8469/8477 (query-Rueckgabe-Rechtsaste).
    // Leerer Query -> searchEmails wird übersprungen; folder sentitems ohne
    // to/email -> enumerateSent-Bridge to=undefined.
    let searchCalls = 0;
    client.searchEmails = async () => { searchCalls++; return { query: '', count: 0, results: [] }; };
    let lastEnumerateArgs = null;
    client.enumerateSent = async (opts) => { lastEnumerateArgs = opts; return { folder: 'sentitems', count: 2, results: [{ id: 'a' }, { id: 'b' }] }; };
    const r1 = await client.searchWithFallback('', { folder: 'sentitems' });
    assert.equal(searchCalls, 0, 'leerer Query durchsucht die OWA-Suche nicht (8449-Falsch)');
    assert.equal(r1.count, 2);
    assert.equal(r1.strategy, 'sentitems-enumeration');
    assert.equal(r1.query, undefined, 'leerer Query ohne to -> query bleibt undefined (8469-Rechtsaste)');
    assert.equal(lastEnumerateArgs.to, undefined, 'weder to noch E-Mail -> to=undefined (8462-Dritter-Operand)');
    assert.equal(lastEnumerateArgs.query, undefined, 'leerer Query -> kein Query-Filter (8463)');

    // Leerer Query + to, Enumeration leer -> NOT FOUND mit to als Query-Rueckgabe.
    client.enumerateSent = async () => ({ folder: 'sentitems', count: 0, results: [] });
    const r2 = await client.searchWithFallback('', { folder: 'sentitems', to: 'bob@example.com' });
    assert.equal(r2.count, 0);
    assert.equal(r2.query, 'bob@example.com', 'to vertritt den leeren Query in der Rueckgabe (8477-Rechtsaste)');
    assert.match(r2.note, /NOT FOUND/);

    // E-Mail im Query + zusaetzliches to -> enumerateSent to=to, query=trimmedQuery.
    client.searchEmails = async () => ({ query: 'alice@example.com', count: 0, results: [] });
    let args2 = null;
    client.enumerateSent = async (opts) => { args2 = opts; return { folder: 'sentitems', count: 0, results: [] }; };
    const r3 = await client.searchWithFallback('alice@example.com', { to: 'bob@example.com' });
    assert.equal(r3.strategy, 'sentitems-enumeration');
    assert.equal(args2.to, 'bob@example.com', 'to wins vor emailInQuery (8462-Linksaste)');
    assert.equal(args2.query, 'alice@example.com', 'Query bleibt Filter, wenn to gesetzt (8463-Inner-Wahr-Seite)');
  });

  test('listRecent, listFolders, navigateFolder, bulkList, and readEmailByConvId', async () => {
    const client = new OwaClient('d-velop.de');
    const dom = makeEl({
      children: [
        makeEl({ attrs: { 'data-convid': 'r1' }, innerText: 'Sender 1\nSubject 1' }),
        makeEl({ attrs: { 'data-convid': 'r2' }, innerText: 'Sender 2\nSubject 2' }),
        makeEl({
          attrs: { 'aria-label': 'Navigation pane' },
          children: [
            makeEl({ attrs: { role: 'treeitem' }, innerText: 'Inbox' }),
            makeEl({ attrs: { role: 'treeitem' }, innerText: 'Sent Items' }),
            makeEl({ attrs: { role: 'treeitem' }, innerText: 'Inbox' })
          ]
        }),
        makeEl({ attrs: { 'aria-label': 'Message list' }, scrollHeight: 900, clientHeight: 200, overflowY: 'scroll' })
      ]
    });
    const page = makeBasePage({
      initialUrl: 'https://outlook.office.com/calendar/view/week',
      $$: async () => [
        { getAttribute: async () => 'b1', innerText: async () => 'A\nB' },
        { getAttribute: async () => 'b2', innerText: async () => 'C\nD' }
      ]
    });
    client.getPage = async () => { client.lastPage = page; return page; };

    await withFakeDom(dom, async () => {
      const recent = await client.listRecent(1);
      assert.equal(recent.folder, 'Inbox');
      assert.equal(recent.count, 1);
      assert.equal(recent.emails[0].id, 'r1');

      page.setUrl('https://outlook.office.com/calendar');
      const folders = await client.listFolders();
      assert.deepEqual(folders.folders, ['Inbox', 'Sent Items']);

      const nav = await client.navigateFolder('drafts');
      assert.equal(nav.folder, 'drafts');
      assert.match(nav.url, /\/mail\/drafts\?realm=d-velop\.de/);

      const bulk = await client.bulkList('inbox', 20);
      assert.equal(bulk.count, 2);
      assert.equal(bulk.emails[0].id, 'b1');
    });

    // readEmailByConvId found after 1 scroll
    let poll = 0;
    const readPage = makeBasePage({
      waitForSelector: async () => true,
      locator: () => ({
        first: () => ({
          count: async () => (++poll >= 2 ? 1 : 0),
          click: async () => {}
        })
      })
    });
    client.getPage = async () => { client.lastPage = readPage; return readPage; };
    client.navigateFolder = async () => ({ folder: 'inbox', url: readPage.url() });
    client._renderReadingPane = async () => ({ title: 'Read OK', contentMarkdown: 'Body' });

    await withFakeDom(dom, async () => {
      const details = await client.readEmailByConvId('conv-99', 'inbox', { timeoutMs: 5000 });
      assert.equal(details.title, 'Read OK');
    });

    // readEmailByConvId timeout
    const timeoutPage = makeBasePage({
      waitForSelector: async () => true,
      locator: () => ({ first: () => ({ count: async () => 0 }) })
    });
    client.getPage = async () => { client.lastPage = timeoutPage; return timeoutPage; };
    await withFakeDom(dom, async () => {
      await assert.rejects(
        () => client._readEmailByConvIdInner('missing-id', 'inbox', { timeoutMs: -1 }),
        /Timeout.*conversation-ID.*nicht gefunden/
      );
    });
  });
});

describe('OwaClient _renderReadingPane', () => {
  test('renders single email HTML to markdown and extracts Teams links', async () => {
    const client = new OwaClient('d-velop.de');
    const paneDom = makeEl({
      attrs: { role: 'main' },
      innerText: 'Hello plain',
      innerHTML: '<h1>Betreff</h1><p>Hallo <strong>Welt</strong></p>'
    });
    const readingPaneHandle = {
      $eval: async () => 'Betreff',
      $$eval: async () => ['https://teams.microsoft.com/l/meetup-join/123'],
      innerHTML: async () => '<h1>Betreff</h1><p>Hallo <strong>Welt</strong></p>',
      evaluate: async () => '<h1>Betreff</h1><p>Hallo <strong>Welt</strong></p>'
    };
    const page = makeBasePage({
      waitForSelector: async () => readingPaneHandle
    });

    await withFakeDom(paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(res.title, 'Betreff');
      assert.deepEqual(res.teamsMeetings, ['https://teams.microsoft.com/l/meetup-join/123']);
      assert.match(res.contentMarkdown, /Welt/);
    });
  });

  test('renders draft editor directly when reading pane shows an unsent draft', async () => {
    const client = new OwaClient('d-velop.de');
    const paneDom = makeEl({
      attrs: { role: 'main' },
      innerText: '[Draft] Entwurf',
      children: [
        makeEl({ attrs: { 'aria-label': 'To', title: 'alice@example.com' }, innerText: 'alice@example.com' }),
        makeEl({ attrs: { contenteditable: 'true', 'aria-label': 'Message body' }, innerText: 'Mein Entwurfstext' })
      ]
    });
    const readingPaneHandle = {
      $eval: async () => 'Draft Subject',
      $$eval: async () => [],
      innerHTML: async () => '<p>Mein Entwurfstext</p>'
    };
    const editorHandle = {
      innerText: async () => 'Mein Entwurfstext'
    };
    const page = makeBasePage({
      waitForSelector: async (sel) => (sel.includes('Message body') ? editorHandle : readingPaneHandle)
    });

    await withFakeDom(paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.match(res.contentMarkdown, /Mein Entwurfstext/);
    });
  });

  test('renders newest conversation card from card stack and supports messageIndex', async () => {
    const client = new OwaClient('d-velop.de');
    const card1 = makeEl({
      innerText: 'Gesendet: Mon 19 Oct 2026 09:00\nAlte Nachricht',
      innerHTML: '<p>Alte Nachricht</p>'
    });
    const card2 = makeEl({
      innerText: 'Gesendet: Mon 19 Oct 2026 14:30\nNeue Nachricht',
      innerHTML: '<p>Neue Nachricht</p>'
    });
    const stack = makeEl({ children: [card1, card2] });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [stack] });
    const readingPaneHandle = {
      $eval: async () => 'Thread Subject',
      $$eval: async () => [],
      innerHTML: async () => '<p>Fallback</p>'
    };
    const page = makeBasePage({ waitForSelector: async () => readingPaneHandle });

    await withFakeDom(paneDom, async () => {
      const newest = await client._renderReadingPane(page);
      assert.equal(newest.conversation?.count, 2);
      assert.match(newest.contentMarkdown, /Neue Nachricht/);

      const older = await client._renderReadingPane(page, { messageIndex: 1 });
      assert.match(older.contentMarkdown, /Alte Nachricht/);
    });
  });

  // =====================================================================
  // BATCH 7b — Lesebereich-Fehlerpfade + Draft-Karten im Konversations-Stapel
  // (Luecken: Throw bei fehlendem Pane, Edit-Button-Klick im meta.draft-Pfad,
  //  draft-compose-readonly + draft-card-Fallback fuer Draft-Karten)
  // =====================================================================

  test('Lesebereich fehlt -> ehrlicher Throw (kein stilles Leeres)', async () => {
    const client = new OwaClient('d-velop.de');
    const page = makeBasePage({ waitForSelector: async () => null });
    await assert.rejects(
      () => client._renderReadingPane(page),
      /Lesebereich nach Klick auf E-Mail nicht geladen/
    );
  });

  test('Draft-Pane: "Entwurf bearbeiten"-Button wird geklickt, dann Editor gelesen', async () => {
    const client = new OwaClient('d-velop.de');
    const paneDom = makeEl({
      attrs: { role: 'main' },
      innerText: '[Draft] Entwurf',
      children: [
        makeEl({ attrs: { 'aria-label': 'To', title: 'alice@example.com' }, innerText: 'alice@example.com' }),
        makeEl({ attrs: { contenteditable: 'true', 'aria-label': 'Message body' }, innerText: 'Mein Entwurfstext' })
      ]
    });
    let editClicked = false;
    const readingPaneHandle = {
      $eval: async () => 'Draft Subject',
      $$eval: async () => [],
      innerHTML: async () => '<p>Mein Entwurfstext</p>'
    };
    const editorHandle = { innerText: async () => 'Mein Entwurfstext' };
    const page = makeBasePage({
      waitForSelector: async (sel) => (sel.includes('Message body') ? editorHandle : readingPaneHandle),
      $: async (sel) => (sel.includes('Entwurf bearbeiten') ? { click: async () => { editClicked = true; } } : null)
    });

    await withFakeDom(paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(editClicked, true, 'der Edit-Button wurde wirklich geklickt');
      assert.equal(res.draft, true);
      assert.equal(res.renderStrategy, 'draft-compose-readonly');
      assert.match(res.contentMarkdown, /Mein Entwurfstext/);
    });
  });

  test('Konversations-Stapel: Draft-Karte via preferDraft -> Editor-Pfad (draft-compose-readonly)', async () => {
    const client = new OwaClient('d-velop.de');
    // Draft-Karte ist NEUER als die Sender-Karte -> order[0] = Draft;
    // preferDraft waehlt sie; der zweite Read trifft sie ueber den Pfad.
    const draftCard = makeEl({
      innerText: 'Gesendet: Mon 19 Oct 2026 15:00\n[Draft] wurde nicht gesendet\nEntwurfstext',
      innerHTML: '<p>Entwurfstext</p>'
    });
    const senderCard = makeEl({
      innerText: 'Gesendet: Mon 19 Oct 2026 09:00\nNormale Nachricht',
      innerHTML: '<p>Normale Nachricht</p>'
    });
    const stack = makeEl({ children: [draftCard, senderCard] });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [stack] });
    let editClicked = false;
    const readingPaneHandle = { $eval: async () => 'Thread', $$eval: async () => [], innerHTML: async () => '<p>x</p>' };
    const editorHandle = { innerText: async () => 'Entwurfstext im Editor' };
    const page = makeBasePage({
      waitForSelector: async (sel) => (sel.includes('Message body') ? editorHandle : readingPaneHandle),
      $: async (sel) => (sel.includes('Entwurf bearbeiten') ? { click: async () => { editClicked = true; } } : null)
    });

    await withFakeDom(paneDom, async () => {
      const res = await client._renderReadingPane(page, { preferDraft: true });
      assert.equal(editClicked, true, 'Edit-Button der Draft-Karte wurde geklickt');
      assert.equal(res.draft, true);
      assert.equal(res.renderStrategy, 'draft-compose-readonly');
      assert.match(res.draftBody, /Entwurfstext im Editor/);
      assert.equal(res.conversation, undefined, 'Draft-Pfad returnt VOR der Konversations-Assembly');
    });
  });

  test('Konversations-Stapel: Draft-Karte ohne Editor -> draft-card-Fallback', async () => {
    const client = new OwaClient('d-velop.de');
    const draftCard = makeEl({
      innerText: 'Gesendet: Mon 19 Oct 2026 15:00\n[Draft] wurde nicht gesendet\nEntwurfstext',
      innerHTML: '<p>Entwurfstext</p>'
    });
    const senderCard = makeEl({
      innerText: 'Gesendet: Mon 19 Oct 2026 09:00\nNormale Nachricht',
      innerHTML: '<p>Normale Nachricht</p>'
    });
    const stack = makeEl({ children: [draftCard, senderCard] });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [stack] });
    const readingPaneHandle = { $eval: async () => 'Thread', $$eval: async () => [], innerHTML: async () => '<p>x</p>' };
    // KEIN Edit-Button ($ default null) -> Fallback auf extractDraftFieldsFromText
    const page = makeBasePage({ waitForSelector: async () => readingPaneHandle });

    await withFakeDom(paneDom, async () => {
      const res = await client._renderReadingPane(page, { preferDraft: true });
      assert.equal(res.draft, true);
      assert.equal(res.renderStrategy, 'draft-card');
      assert.match(res.draftBody, /Entwurfstext/);
      assert.match(res.contentMarkdown, /Entwurfstext/);
    });
  });
});

describe('OwaClient attachments, toggleFlag, archiveEmail, discardDraft', () => {
  let tmpDir;
  beforeEach(() => {
    // saveAttachments-Guard: destDir MUSS innerhalb des Home-Verzeichnisses liegen
    tmpDir = fs.mkdtempSync(path.join(os.homedir(), '.outlook-mcp-att-test-'));
  });
  afterEach(() => {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  });

  test('_openEmailForAttachments, _scanAttachments, listAttachments, and saveAttachments', async () => {
    const client = new OwaClient('d-velop.de');
    const attContainer = makeEl({
      attrs: { 'aria-label': 'Anlagen' },
      children: [
        makeEl({
          tagName: 'BUTTON',
          attrs: { role: 'button' },
          innerText: 'bericht.pdf',
          children: [makeEl({ attrs: { 'data-icon-name': 'Download' } })]
        })
      ]
    });
    const inlineImg = makeEl({
      tagName: 'IMG',
      attrs: {
        src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
        alt: 'Screenshot 1'
      },
      rect: { width: 320, height: 200 }
    });
    const paneDom = makeEl({
      attrs: { role: 'main' },
      children: [attContainer, inlineImg]
    });

    let clickedRow = false;
    const chipEl = attContainer.children[0];
    const chipHandle = {
      evaluate: async (fn) => fn(chipEl),
      scrollIntoViewIfNeeded: async () => {},
      $: async (sel) => (sel.includes('Download') ? { click: async () => {} } : null),
      hover: async () => {},
      click: async () => {},
      dispose: async () => {}
    };
    const fakeDownload = {
      suggestedFilename: () => 'bericht.pdf',
      saveAs: async (dest) => { fs.writeFileSync(dest, 'PDF-DATA'); }
    };
    const page = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => [{ click: async () => { clickedRow = true; } }],
      evaluateHandle: async () => ({
        getProperties: async () => new Map([['0', chipHandle]]),
        dispose: async () => {}
      }),
      waitForEvent: async (ev) => (ev === 'download' ? fakeDownload : null)
    });
    client.getPage = async () => page;

    await withFakeDom(paneDom, async () => {
      const listRes = await client.listAttachments({ index: 0 });
      assert.equal(clickedRow, true);
      assert.equal(listRes.chips.length, 1);
      assert.equal(listRes.chips[0].name, 'bericht.pdf');
      assert.equal(listRes.inlineImages.length, 1);

      const saveRes = await client.saveAttachments({ index: 0, destDir: tmpDir, includeInlineImages: true });
      assert.ok(saveRes.saved.length >= 1);
      assert.ok(fs.existsSync(path.join(tmpDir, 'bericht.pdf')));
    });

    // Empty rows throws
    const emptyPage = makeBasePage({ waitForSelector: async () => true, $$: async () => [] });
    client.getPage = async () => emptyPage;
    await assert.rejects(() => client._openEmailForAttachments({ index: 0 }), /Keine E-Mails/);
  });

  test('saveAttachments: fehlender Lesebereich wird als Fehler weitergegeben', async () => {
    const client = new OwaClient('d-velop.de');
    client._openEmailForAttachments = async () => makeBasePage();

    await withFakeDom(makeEl({}), async () => {
      await assert.rejects(
        () => client.saveAttachments({ index: 0, destDir: tmpDir }),
        /Lesebereich nicht gefunden/
      );
    });
  });

  // =====================================================================
  // BATCH 7b — _openEmailForAttachments: folder-Zweig + id-Pfad
  // (Luecken: navigateFolder-Verdrahtung, id-Zeile finden+klicken,
  //  id-Timeout mit Scroll-Enumeration)
  // =====================================================================

  test('_openEmailForAttachments: folder -> navigateFolder wird aufgerufen', async () => {
    const client = new OwaClient('d-velop.de');
    const navCalls = [];
    client.navigateFolder = async (f) => { navCalls.push(f); return { folder: f }; };
    let clicked = false;
    const page = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => [{ click: async () => { clicked = true; } }]
    });
    client.getPage = async () => page;

    const res = await client._openEmailForAttachments({ folder: 'sentitems', index: 0 });
    assert.deepEqual(navCalls, ['sentitems'], 'der Ordner wurde vor dem Listen-Klick navigiert');
    assert.equal(clicked, true);
    assert.strictEqual(res, page);
  });

  test('_openEmailForAttachments: id-Pfad -> Zeile gefunden und geklickt', async () => {
    const client = new OwaClient('d-velop.de');
    let clicked = false;
    const page = makeBasePage({
      waitForSelector: async () => true,
      locator: () => ({
        first: () => ({
          count: async () => 1,
          click: async () => { clicked = true; }
        })
      })
    });
    client.getPage = async () => page;

    const res = await client._openEmailForAttachments({ id: 'conv-42' });
    assert.equal(clicked, true, 'die Ziel-Zeile wurde direkt geklickt (kein Scroll-Timeout)');
    assert.strictEqual(res, page);
  });

  test('_openEmailForAttachments: id-Pfad Timeout -> Scroll-Enumeration + ehrlicher Throw', async () => {
    const client = new OwaClient('d-velop.de');
    let scrollEvaluates = 0;
    const page = makeBasePage({
      waitForSelector: async () => true,
      locator: () => ({ first: () => ({ count: async () => 0, click: async () => {} }) }),
      evaluate: async (fn, ...args) => { scrollEvaluates++; return fn(...args); }
    });
    client.getPage = async () => page;

    // Leerer Fake-DOM: die Scroll-Enumeration laeuft ins Leere, das kurze
    // timeoutMs verhindert eine echte 60s-Schleife.
    await withFakeDom(makeEl({}), async () => {
      await assert.rejects(
        () => client._openEmailForAttachments({ id: 'ghost', timeoutMs: 30 }),
        /Timeout.*Scroll-Enumeration/
      );
    });
    assert.ok(scrollEvaluates > 0, 'die Scroll-Enumeration wurde wirklich gefahren');
  });

  // =====================================================================
  // BATCH 7c — saveAttachments: Default-Zielordner, Home-Guard, Namens-
  // kollission, Trigger-Kaskade (direkt/hover/Vorschau/keiner), Download-
  // fehlerpfad und Weg B (Inline-Bilder, wenn KEIN Chip gespeichert wurde)
  // =====================================================================

  // evaluateHandle-Simulation: das evaluate-Callback laeuft ECHT gegen das
  // Fake-DOM; das Ergebnis-Array wird wie bei Playwright in Element-Handles
  // verpackt (getProperties -> Map '0','1',... -> dispose).
  const chipHandleFor = (el, over = {}) => ({
    evaluate: async (fn) => fn(el),
    scrollIntoViewIfNeeded: async () => {},
    $: async () => null,
    hover: async () => {},
    click: async () => {},
    dispose: async () => {},
    ...over
  });
  const handleArrayFor = (els, factory) => ({
    getProperties: async () => new Map((els || []).map((el, i) => [String(i), factory(el, i)])),
    dispose: async () => {}
  });
  const runHandleFn = (els, factory) => async (fn, ...args) => handleArrayFor(fn(...args), (el, i) => chipHandleFor(el, factory(el, i)));

  test('saveAttachments: Default-Zielordner unter ~/projects/outlook-attachments + Chip-Download', async () => {
    const client = new OwaClient('d-velop.de');
    const chipEl = makeEl({ tagName: 'BUTTON', attrs: { role: 'button' }, innerText: 'bericht.pdf' });
    const attContainer = makeEl({ attrs: { 'aria-label': 'Anlagen' }, children: [chipEl] });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [attContainer] });
    const triggerHandle = { click: async () => {} };
    const fakeDownload = { suggestedFilename: () => 'bericht.pdf', saveAs: async (dest) => { fs.writeFileSync(dest, 'PDF-DATA'); } };
    const page = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => [{ click: async () => {} }],
      evaluateHandle: runHandleFn(null, () => ({ $: async (sel) => (sel.includes('Download') ? triggerHandle : null) })),
      waitForEvent: async (ev) => (ev === 'download' ? fakeDownload : null)
    });
    client.getPage = async () => page;

    let res;
    await withFakeDom(paneDom, async () => {
      res = await client.saveAttachments({ index: 0 });
    });
    try {
      const stampRoot = path.join(os.homedir(), 'projects', 'outlook-attachments');
      assert.ok(res.destDir.startsWith(stampRoot), 'Default-Ziel liegt unter ~/projects/outlook-attachments');
      assert.match(res.destDir, /\d{4}-\d{2}-\d{2}-\d{2}-\d{2}-\d{2}$/, 'Zeitstempel-Unterordner');
      assert.equal(res.savedCount, 1);
      assert.equal(res.saved[0].source, 'chip-download');
      assert.ok(fs.existsSync(res.saved[0].file));
    } finally {
      // Erst die Pruefungen, dann wegraeumen (sonst loescht der Cleanup
      // die gerade gepruefte Datei).
      if (res && res.destDir) fs.rmSync(res.destDir, { recursive: true, force: true });
    }
  });

  test('saveAttachments: Home-Guard lehnt destDir ausserhalb von ~ ab', async () => {
    const client = new OwaClient('d-velop.de');
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [] });
    const page = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => [{ click: async () => {} }],
      evaluateHandle: runHandleFn(null, () => ({}))
    });
    client.getPage = async () => page;

    await withFakeDom(paneDom, async () => {
      await assert.rejects(
        () => client.saveAttachments({ index: 0, destDir: '/tmp/evil-attachments' }),
        /destDir muss innerhalb des Home-Verzeichnisses liegen/
      );
    });
  });

  test('saveAttachments: Namens-Kollission -> zweiter Chip wird bericht-1.pdf', async () => {
    const client = new OwaClient('d-velop.de');
    const chipA = makeEl({ tagName: 'BUTTON', attrs: { role: 'button' }, innerText: 'bericht.pdf' });
    const chipB = makeEl({ tagName: 'BUTTON', attrs: { role: 'button' }, innerText: 'bericht.pdf' });
    const attContainer = makeEl({ attrs: { 'aria-label': 'Anlagen' }, children: [chipA, chipB] });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [attContainer] });
    const triggerHandle = { click: async () => {} };
    const fakeDownload = { suggestedFilename: () => 'bericht.pdf', saveAs: async (dest) => { fs.writeFileSync(dest, 'X'); } };
    const page = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => [{ click: async () => {} }],
      evaluateHandle: runHandleFn(null, () => ({ $: async (sel) => (sel.includes('Download') ? triggerHandle : null) })),
      waitForEvent: async (ev) => (ev === 'download' ? fakeDownload : null)
    });
    client.getPage = async () => page;

    await withFakeDom(paneDom, async () => {
      const res = await client.saveAttachments({ index: 0, destDir: tmpDir });
      assert.equal(res.savedCount, 2, 'beide Chips werden gespeichert');
      assert.match(res.saved[0].file, /bericht\.pdf$/);
      assert.match(res.saved[1].file, /bericht-1\.pdf$/, 'uniqueTarget weicht die Kollission auf');
    });
  });

  test('saveAttachments: Chip-Name/Scroll scheitern + Download fehlt -> generischer Name im failed', async () => {
    const client = new OwaClient('d-velop.de');
    const chipEl = makeEl({ tagName: 'BUTTON', attrs: { role: 'button' }, innerText: 'bericht.pdf' });
    const attContainer = makeEl({ attrs: { 'aria-label': 'Anlagen' }, children: [chipEl] });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [attContainer] });
    const triggerHandle = { click: async () => {} };
    // evaluate wirft (Chip rerendert) -> Name faellt auf 'anhang' zurueck;
    // scroll wirft (unkritisch); waitForEvent liefert KEIN download-Event
    // -> TypeError im Download-Block -> failed mit Escaped-Error.
    const chipHandle = {
      evaluate: async () => { throw new Error('chip rerendert'); },
      scrollIntoViewIfNeeded: async () => { throw new Error('scroll kaputt'); },
      $: async (sel) => (sel.includes('Download') ? triggerHandle : null),
      hover: async () => {},
      click: async () => {},
      dispose: async () => {}
    };
    const page = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => [{ click: async () => {} }],
      evaluateHandle: async (fn, ...args) => handleArrayFor(fn(...args), () => chipHandle)
    });
    client.getPage = async () => page;

    await withFakeDom(paneDom, async () => {
      const res = await client.saveAttachments({ index: 0, destDir: tmpDir });
      assert.equal(res.success, false);
      assert.equal(res.failed.length, 1);
      assert.equal(res.failed[0].name, 'anhang', 'Name faellt bei Ausnahme-Problem auf generisch zurueck');
      assert.match(res.failed[0].error, /suggestedFilename/);
      assert.ok(page.pressedKeys.includes('Escape'), 'Escape wird nach dem Fehlschlag gedrueckt');
    });
  });

  test('saveAttachments: Trigger erst nach Hover gefunden -> chip-download', async () => {
    const client = new OwaClient('d-velop.de');
    const chipEl = makeEl({ tagName: 'BUTTON', attrs: { role: 'button' }, innerText: 'foto.png' });
    const attContainer = makeEl({ attrs: { 'aria-label': 'Anlagen' }, children: [chipEl] });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [attContainer] });
    const triggerHandle = { click: async () => {} };
    let hoverCalled = false;
    let selRound = 0;
    const chipHandle = {
      evaluate: async (fn) => fn(chipEl),
      scrollIntoViewIfNeeded: async () => {},
      // Runde 1 (3 Kandidaten): alles null; Runde 2 (nach Hover): Trigger
      $: async (sel) => (++selRound > 3 && sel.includes('Download') ? triggerHandle : null),
      hover: async () => { hoverCalled = true; },
      click: async () => {},
      dispose: async () => {}
    };
    const fakeDownload = { suggestedFilename: () => 'foto.png', saveAs: async (dest) => { fs.writeFileSync(dest, 'PNG'); } };
    const page = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => [{ click: async () => {} }],
      evaluateHandle: async (fn, ...args) => handleArrayFor(fn(...args), () => chipHandle),
      waitForEvent: async (ev) => (ev === 'download' ? fakeDownload : null)
    });
    client.getPage = async () => page;

    await withFakeDom(paneDom, async () => {
      const res = await client.saveAttachments({ index: 0, destDir: tmpDir });
      assert.equal(hoverCalled, true, 'der Hover-Fallback wurde gefahren');
      assert.equal(res.savedCount, 1);
      assert.equal(res.saved[0].source, 'chip-download');
    });
  });

  test('saveAttachments: Trigger erst in der Vorschau -> chip-vorschau-download', async () => {
    const client = new OwaClient('d-velop.de');
    const chipEl = makeEl({ tagName: 'BUTTON', attrs: { role: 'button' }, innerText: 'scan.pdf' });
    const attContainer = makeEl({ attrs: { 'aria-label': 'Anlagen' }, children: [chipEl] });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [attContainer] });
    const triggerHandle = { click: async () => {} };
    let chipClicked = false;
    const chipHandle = {
      evaluate: async (fn) => fn(chipEl),
      scrollIntoViewIfNeeded: async () => {},
      $: async () => null, // kein Trigger am Chip noch nach Hover
      hover: async () => {},
      click: async () => { chipClicked = true; },
      dispose: async () => {}
    };
    const fakeDownload = { suggestedFilename: () => 'scan.pdf', saveAs: async (dest) => { fs.writeFileSync(dest, 'PDF'); } };
    const page = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => [{ click: async () => {} }],
      evaluateHandle: async (fn, ...args) => handleArrayFor(fn(...args), () => chipHandle),
      // Vorschau-Panel: nur der OHNE Dialog-Praefixende Selektor trifft
      $: async (sel) => (sel === '[data-icon-name="Download"]' ? triggerHandle : null),
      waitForEvent: async (ev) => (ev === 'download' ? fakeDownload : null)
    });
    client.getPage = async () => page;

    await withFakeDom(paneDom, async () => {
      const res = await client.saveAttachments({ index: 0, destDir: tmpDir });
      assert.equal(chipClicked, true, 'der Chip-Klick oeffnet die Vorschau');
      assert.equal(res.savedCount, 1);
      assert.equal(res.saved[0].source, 'chip-vorschau-download', 'die Quelle benennt den Vorschau-Umweg ehrlich');
    });
  });

  test('saveAttachments: kein Trigger anywhere -> failed + Escape, kein Throw', async () => {
    const client = new OwaClient('d-velop.de');
    const chipEl = makeEl({ tagName: 'BUTTON', attrs: { role: 'button' }, innerText: 'kaputt.docx' });
    const attContainer = makeEl({ attrs: { 'aria-label': 'Anlagen' }, children: [chipEl] });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [attContainer] });
    const page = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => [{ click: async () => {} }],
      evaluateHandle: runHandleFn(null, () => ({})) // $ immer null, Vorschaupage.$ auch
    });
    client.getPage = async () => page;

    await withFakeDom(paneDom, async () => {
      const res = await client.saveAttachments({ index: 0, destDir: tmpDir });
      assert.equal(res.success, false);
      assert.equal(res.failed.length, 1);
      assert.match(res.failed[0].error, /Kein Download-Trigger gefunden/);
      assert.ok(page.pressedKeys.includes('Escape'), 'Escape schliesst die halb-offene Vorschau');
    });
  });

  test('saveAttachments: chips mit label im Container- und strict-Fallback-Pfad werden aufgeloest', async () => {
    const client = new OwaClient('d-velop.de');
    const chip = makeEl({ tagName: 'BUTTON', attrs: { role: 'button', 'aria-label': 'Outlook Item' }, innerText: 'Outlook Item' });
    const container = makeEl({ attrs: { 'aria-label': 'Attachments' }, children: [chip] });
    const image = makeEl({ tagName: 'IMG', attrs: { src: 'data:image/png;base64,AAAA', alt: 'inline.png' }, rect: { width: 120, height: 80 } });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [container, image] });
    const handles = [chipHandleFor(chip), chipHandleFor(chip)];
    let handleIndex = 0;
    const page = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => [{ click: async () => {} }],
      evaluateHandle: async (fn, ...args) => handleArrayFor(fn(...args), () => handles[handleIndex++]),
      $: async () => null
    });
    client.getPage = async () => page;

    await withFakeDom(paneDom, async () => {
      const res = await client.saveAttachments({ index: 0, destDir: tmpDir, includeInlineImages: false });
      assert.equal(res.success, false);
      assert.equal(res.failed.length, 1);
      assert.equal(res.failed[0].name, 'Outlook Item');
      assert.deepEqual(res.scanned.inlineImageCount, 1);
    });
  });

  test('saveAttachments: Weg B — Inline-Bild wird gespeichert, wenn kein Chip ueber Weg A ging', async () => {
    const client = new OwaClient('d-velop.de');
    const inlineImg = makeEl({
      tagName: 'IMG',
      attrs: {
        src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
        alt: 'Screenshot 1'
      },
      rect: { width: 320, height: 200 }
    });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [inlineImg] });
    const page = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => [{ click: async () => {} }],
      evaluateHandle: runHandleFn(null, () => ({})) // keine Chips -> saved bleibt leer
    });
    client.getPage = async () => page;

    await withFakeDom(paneDom, async () => {
      const res = await client.saveAttachments({ index: 0, destDir: tmpDir, includeInlineImages: true });
      assert.equal(res.savedCount, 1, 'Weg B extrahiert das Inline-Bild');
      assert.equal(res.saved[0].source, 'inline-image');
      assert.match(res.saved[0].file, /inline-bild-1\.png$/);
      assert.ok(fs.existsSync(res.saved[0].file));
      assert.ok(res.saved[0].sizeBytes > 0);
    });
  });

  test('saveAttachments: blob-Bild, ungueltige Inline-Quelle und Alt-Dateiname', async () => {
    const client = new OwaClient('d-velop.de');
    const blobImage = makeEl({
      tagName: 'IMG',
      attrs: { src: 'blob:mail-image', alt: 'inline.jpeg' },
      rect: { width: 200, height: 100 }
    });
    const failedImage = makeEl({
      tagName: 'IMG', attrs: { src: 'blob:unavailable' }, rect: { width: 200, height: 100 }
    });
    const ignoredImage = makeEl({
      tagName: 'IMG', attrs: { src: 'https://example.test/external.png' }, rect: { width: 200, height: 100 }
    });
    const tinyImage = makeEl({
      tagName: 'IMG', attrs: { src: 'data:image/png;base64,AAAA' }, rect: { width: 20, height: 20 }
    });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [blobImage, failedImage, ignoredImage, tinyImage] });
    const page = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => [{ click: async () => {} }],
      evaluateHandle: runHandleFn(null, () => ({}))
    });
    client.getPage = async () => page;
    const originalFetch = globalThis.fetch;
    globalThis.fetch = async (src) => {
      if (src === 'blob:unavailable') throw new Error('blob expired');
      return {
        blob: async () => ({ type: 'image/jpeg', arrayBuffer: async () => Uint8Array.from([1, 2, 3]).buffer })
      };
    };

    try {
      await withFakeDom(paneDom, async () => {
        const res = await client.saveAttachments({ index: 0, destDir: tmpDir });
        assert.equal(res.savedCount, 1);
        assert.match(res.saved[0].file, /inline\.jpeg$/);
        assert.equal(res.failed.length, 1);
        assert.equal(res.failed[0].name, 'inline-bild-2');
        assert.match(res.failed[0].error, /blob expired/);
        assert.equal(fs.readFileSync(res.saved[0].file).toString('hex'), '010203');
      });
    } finally {
      globalThis.fetch = originalFetch;
    }
  });

  test('toggleFlag and archiveEmail succeed when found and throw when missing', async () => {
    const client = new OwaClient('d-velop.de');
    let flagClicked = false;
    let archiveClicked = false;
    const row = {
      getAttribute: async () => 'cid-1',
      click: async () => {}
    };
    const page = makeBasePage({
      waitForSelector: async (sel) => {
        if (sel.includes('Flag')) return { click: async () => { flagClicked = true; } };
        if (sel.includes('Archive')) return { click: async () => { archiveClicked = true; } };
        return true;
      },
      $$: async () => [row]
    });
    client.getPage = async () => page;
    client.navigateFolder = async () => ({ folder: 'inbox', url: page.url() });

    const fRes = await client.toggleFlag('cid-1', 'flagged');
    assert.equal(fRes.success, true);
    assert.equal(flagClicked, true);

    const aRes = await client.archiveEmail('cid-1', 'inbox');
    assert.equal(aRes.success, true);
    assert.equal(archiveClicked, true);

    // Missing convid throws
    const missingPage = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => [],
      evaluate: async () => {}
    });
    client.getPage = async () => missingPage;
    await assert.rejects(() => client.toggleFlag('missing', 'inbox'), /nicht in Ordner/);
    await assert.rejects(() => client.archiveEmail('missing', 'inbox'), /nicht in Ordner/);
  });

  test('discardDraft validates params, triggers delete-key, confirms dialog, and verifies removal', async () => {
    const client = new OwaClient('d-velop.de');
    await assert.rejects(() => client.discardDraft({}), /ist erforderlich/);

    let deleted = false;
    const draftRow = {
      getAttribute: async () => 'draft-1',
      innerText: async () => '[Draft] Test Entwurf',
      click: async () => {}
    };
    let confirmed = false;
    const dialogDom = makeEl({
      children: [
        makeEl({
          attrs: { role: 'dialog' },
          innerText: 'Möchten Sie diesen Entwurf wirklich verwerfen?',
          children: [
            makeEl({ tagName: 'BUTTON', innerText: 'Abbrechen' }),
            makeEl({ tagName: 'BUTTON', innerText: 'Verwerfen', onClick: () => { confirmed = true; } })
          ]
        })
      ]
    });
    const page = makeBasePage({
      waitForSelector: async () => true,
      $$: async () => (deleted ? [] : [draftRow]),
      keyPress: async (k) => { if (k === 'Delete') deleted = true; }
    });
    client.getPage = async () => page;
    client.navigateFolder = async () => ({ folder: 'drafts', url: page.url() });

    await withFakeDom(dialogDom, async () => {
      const res = await client.discardDraft({ id: 'draft-1' });
      assert.equal(res.success, true);
      assert.equal(confirmed, true);
    });

    // Not found in drafts throws
    deleted = true;
    await withFakeDom(dialogDom, async () => {
      await assert.rejects(() => client.discardDraft({ query: 'nonexistent' }), /nicht gefunden/);
    });
  });
});

// ---------------------------------------------------------------------------
// isOnInbox (Fast-Path-Helfer, 2027-01-01 Perf-Goal)
// Hintergrund: OWA normalisiert /mail/inbox per SPA-Redirect auf /mail/. Ein
// strikter Substring-Check liesse listRecent bei jedem Aufruf neu navigieren.
// isOnInbox erkennt beide Inbox-Formen, schliesst aber konkrete Ordnerpfade aus.
// ---------------------------------------------------------------------------
describe('isOnInbox (Inbox-Erkennung in normalisierter Form)', () => {
  test('normalisierte Inbox-URL /mail/ (mit Query) gilt als Inbox', () => {
    assert.equal(isOnInbox('https://outlook.cloud.microsoft/mail/?realm=d-velop.de'), true);
    assert.equal(isOnInbox('https://outlook.cloud.microsoft/mail/'), true);
  });

  test('explizite /mail/inbox-URL (mit/ohne Query) gilt als Inbox', () => {
    assert.equal(isOnInbox('https://outlook.cloud.microsoft/mail/inbox?realm=d-velop.de'), true);
    assert.equal(isOnInbox('https://outlook.office.com/mail/inbox'), true);
    assert.equal(isOnInbox('https://outlook.office.com/mail/inbox/'), true);
  });

  test('beide Hosts (office + cloud.microsoft) werden erkannt', () => {
    assert.equal(isOnInbox('https://outlook.office.com/mail/?realm=adesso.de'), true);
    assert.equal(isOnInbox('https://outlook.cloud.microsoft/mail/inbox'), true);
  });

  test('Hash-Variante (/mail/#inbox) gilt als Inbox', () => {
    assert.equal(isOnInbox('https://outlook.cloud.microsoft/mail/#inbox'), true);
  });

  test('andere Ordner (sentitems/archive/drafts) sind KEINE Inbox', () => {
    assert.equal(isOnInbox('https://outlook.cloud.microsoft/mail/sentitems?realm=d-velop.de'), false);
    assert.equal(isOnInbox('https://outlook.office.com/mail/archive'), false);
    assert.equal(isOnInbox('https://outlook.cloud.microsoft/mail/drafts'), false);
    assert.equal(isOnInbox('https://outlook.office.com/mail/deleteditems'), false);
  });

  test('Kalender-/Sonstiges-Views sind KEINE Inbox', () => {
    assert.equal(isOnInbox('https://outlook.office.com/calendar/view/week'), false);
    assert.equal(isOnInbox('https://outlook.cloud.microsoft/calendar/view/month'), false);
    assert.equal(isOnInbox('https://outlook.office.com/mail/') === false, false); // Sanity: /mail/ IST Inbox
  });

  test('leere / ungueltige URLs sicher (kein Throw)', () => {
    assert.equal(isOnInbox(''), false);
    assert.equal(isOnInbox(null), false);
    assert.equal(isOnInbox(undefined), false);
    assert.equal(isOnInbox('about:blank'), false);
  });

  test('Achtung: /mailbox oder /mailing darf nicht als /mail/-Inbox treffen', () => {
    // Substring-Falle: '/mailbox' enthaelt '/mail' — die Regex verlangt '/mail/' + Inbox-Form.
    assert.equal(isOnInbox('https://outlook.office.com/mailbox/inbox'), false);
    assert.equal(isOnInbox('https://outlook.office.com/mailing/list'), false);
  });
});
