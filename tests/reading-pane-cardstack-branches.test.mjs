// Cluster B13 (2027-01-02): Blankett-Zweige im Karten-Stapel-Evaluate von
// _renderReadingPane (src/owa.js ab 8536). Die bestehenden Tests
// (owa-client-mail.test.mjs) decken Happy-Path + Draft + Batch-7b-Fehlerpfade;
// hier die Luecken aus gaps-7 (dateish-Cluster, 10 Records):
//   - 8541: dateish('') -> rechte AST von `s || ''` (Karte ohne Text)
//   - 8556 x2: QUORUM-Tiebreaker — zweiter Kandidat mit HOEHEREM withDate
//     (`withDate > best.withDate`) und gleicher Stand mit Enthaltensein
//     (`withDate === best.withDate && best.el.contains(c)`)
//   - 8561: pane.innerText leer -> rechte AST von `pane.innerText || ''`
//   - 8570 x2: draftBody-Fallback-Kette — editor.innerText leer (textContent
//     zaehlt) und BEIDE leer (|| ''-Rechtsasta)
//   - 8580: Parent-Kette gerissen -> `if (!p)` no-path (wahre Seite)
//   - 8584: best.el IST das Pane -> containerPath leer (zweite Disjunktion)
//   - 8589 + 8591: Karte mit leerem innerText -> `k.innerText || ''` und
//     `if (!text) continue`
// page.evaluate laeuft HIER im Node-Prozess gegen das Fake-DOM
// (globalThis.document) — damit zaehlen ihre Zweige in node.lcov.
import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { OwaClient } from '../src/owa.js';

// --- Minimal-Fake-DOM (gespiegelt aus owa-client-mail.test.mjs) -----------
function makeEl({
  tagName = 'DIV',
  attrs = {},
  innerText = '',
  textContent = null,
  innerHTML = '',
  children = [],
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
    classList: { contains: (c) => classList.includes(c) },
    getAttribute(name) {
      return Object.prototype.hasOwnProperty.call(this.attrs, name) ? this.attrs[name] : null;
    },
    contains(other) {
      let cur = other;
      while (cur) {
        if (cur === this) return true;
        cur = cur.parentElement;
      }
      return false;
    },
    querySelectorAll(sel) { return matchTree(this, sel, false); },
    querySelector(sel) { return matchTree(this, sel, false)[0] || null; }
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
    if (check && selectors.some((s) => matchSingleSelector(node, s))) out.push(node);
    for (const ch of node.children || []) walk(ch, true);
  };
  walk(root, includeSelf);
  return out;
}

async function withFakeDom(root, fn) {
  const prevDoc = globalThis.document;
  globalThis.document = {
    body: root,
    querySelector: (sel) => matchTree(root, sel, true)[0] || null,
    querySelectorAll: (sel) => matchTree(root, sel, true)
  };
  try {
    return await fn();
  } finally {
    if (prevDoc === undefined) delete globalThis.document;
    else globalThis.document = prevDoc;
  }
}

function makeBasePage(overrides = {}) {
  return {
    waitForTimeout: async () => {},
    waitForSelector: async (sel, opts) => (overrides.waitForSelector ? overrides.waitForSelector(sel, opts) : null),
    $: async (sel) => (overrides.$ ? overrides.$(sel) : null),
    evaluate: async (fn, ...args) => (overrides.evaluate ? overrides.evaluate(fn, ...args) : fn(...args))
  };
}

const D1 = 'Gesendet: Mon 19 Oct 2026 09:00';
const D2 = 'Gesendet: Mon 19 Oct 2026 14:30';

describe('Karten-Stapel-Evaluate: Blankett-Zweige (Cluster B13)', () => {
  test('Karte ohne Text: dateish("") und leeres innerText werden sauber übersprungen', async () => {
    // 8541 (s || '' rechts), 8589 (innerText || '' rechts), 8591 (!text continue):
    // die Geist-Karte zaehlt weder als Datums-Karte noch als Karten-Inhalt.
    const client = new OwaClient('d-velop.de');
    const cardA = makeEl({ tagName: 'SPAN', innerText: `${D1}\nAlte Nachricht`, innerHTML: '<p>Alte Nachricht</p>' });
    const cardGhost = makeEl({ tagName: 'SPAN', innerText: '' });
    const cardB = makeEl({ tagName: 'SPAN', innerText: `${D2}\nNeue Nachricht`, innerHTML: '<p>Neue Nachricht</p>' });
    const stack = makeEl({ children: [cardA, cardGhost, cardB] });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [stack] });
    const readingPaneHandle = { $eval: async () => 'Thread', $$eval: async () => [], innerHTML: async () => '<p>x</p>' };
    const page = makeBasePage({ waitForSelector: async () => readingPaneHandle });

    await withFakeDom(paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(res.conversation?.count, 2, 'Geist-Karte ist kein Karten-Inhalt (2 von 3 Kindern)');
      assert.match(res.contentMarkdown, /Neue Nachricht/);
    });
  });

  test('QUORUM-Tiebreaker: hoeherer Stand schlaegt, Gleichstand mit Enthaltensein auch', async () => {
    // 8556 x2: A (2 Datums-Karten) -> B (3, > 2, wins) -> C (3, == 3 und
    // B enthaelt C ueber mid) — der letzte Kandidat wird per contains-Tie
    // zum Stapel. C-Zaehler = Nachweis, dass der Tiebreaker zieht.
    const client = new OwaClient('d-velop.de');
    const a1 = makeEl({ tagName: 'SPAN', innerText: D1 });
    const a2 = makeEl({ tagName: 'SPAN', innerText: D2 });
    const candA = makeEl({ children: [a1, a2] });
    const b1 = makeEl({ tagName: 'SPAN', innerText: D1 });
    const b2 = makeEl({ tagName: 'SPAN', innerText: D2 });
    const b3 = makeEl({ tagName: 'SPAN', innerText: D1 });
    const c1 = makeEl({ tagName: 'SPAN', innerText: D2, innerHTML: '<p>Eins</p>' });
    const c2 = makeEl({ tagName: 'SPAN', innerText: D1, innerHTML: '<p>Zwei</p>' });
    const c3 = makeEl({ tagName: 'SPAN', innerText: D2, innerHTML: '<p>Drei</p>' });
    const candC = makeEl({ children: [c1, c2, c3] });
    const mid = makeEl({ children: [candC] });
    const candB = makeEl({ children: [b1, b2, b3, mid] });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [candA, candB] });
    const readingPaneHandle = { $eval: async () => 'Thread', $$eval: async () => [], innerHTML: async () => '<p>x</p>' };
    const page = makeBasePage({ waitForSelector: async () => readingPaneHandle });

    await withFakeDom(paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(res.conversation?.count, 3, 'Tiebreaker hat C (3 Karten) gegen B (3 + mid) gewaehlt');
      assert.match(res.contentMarkdown, /Drei/, 'Zielkarte ist die letzte mit dem maximalen Datum (c3)');
    });
  });

  test('kein Stapel + pane.innerText leer: draft-Check laeuft ueber den ""-Fallback', async () => {
    // 8561: pane.innerText ist leer -> `pane.innerText || ''` rechte AST;
    // draft false, kein Editor -> no-conversation-stack, dann Ganz-Pane-Fallback.
    const client = new OwaClient('d-velop.de');
    const paneDom = makeEl({ attrs: { role: 'main' }, innerText: '', children: [makeEl({ tagName: 'SPAN', innerText: 'nur Text' })] });
    const readingPaneHandle = { $eval: async () => 'Thema', $$eval: async () => [], innerHTML: async () => '<p>Ganz-Pane-Inhalt</p>' };
    const page = makeBasePage({ waitForSelector: async () => readingPaneHandle });

    await withFakeDom(paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(res.conversation, undefined);
      assert.match(res.contentMarkdown, /Ganz-Pane-Inhalt/, 'Fallback auf die alte Ganz-Pane-Rendering');
    });
  });

  test('Draft ohne Stapel: draftBody faellt auf editor.textContent zurueck', async () => {
    // 8570 (1. Kette): editor.innerText leer, textContent traegt den Text.
    const client = new OwaClient('d-velop.de');
    const field = makeEl({ tagName: 'SPAN', attrs: { 'aria-label': 'To' }, innerText: 'alice@example.com' });
    const editor = makeEl({
      tagName: 'DIV',
      attrs: { contenteditable: 'true', 'aria-label': 'Message body' },
      innerText: '',
      textContent: 'Draft-Text aus textContent'
    });
    const paneDom = makeEl({ attrs: { role: 'main' }, innerText: '[Draft] wurde nicht gesendet', children: [field, editor] });
    const readingPaneHandle = { $eval: async () => 'Draft Subject', $$eval: async () => [], innerHTML: async () => '<p>x</p>' };
    // Das contenteditable-WaitForSelector liefert null -> draft-card-Fallback.
    const page = makeBasePage({ waitForSelector: async (sel) => (sel.includes('Message body') ? null : readingPaneHandle) });

    await withFakeDom(paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(res.draft, true);
      assert.equal(res.renderStrategy, 'draft-card');
      assert.match(res.draftBody, /Draft-Text aus textContent/, 'textContent hat den leeren innerText ersetzt');
    });
  });

  test('Draft ohne Text ueberall: draftBody wird leer, Rendering laeuft trotzdem', async () => {
    // 8570 (2. Kette): editor.innerText UND textContent leer -> || ''-Rechtsast.
    // Leerer draftBody verhindert den Attempt-Break -> nach 3 Attempts rendert
    // der draft-card-Pfad mit dem Pane-innerHTML.
    const client = new OwaClient('d-velop.de');
    const editor = makeEl({
      tagName: 'DIV',
      attrs: { contenteditable: 'true', 'aria-label': 'Message body' },
      innerText: '',
      textContent: ''
    });
    const paneDom = makeEl({ attrs: { role: 'main' }, innerText: '[Draft] wurde nicht gesendet', children: [editor] });
    const readingPaneHandle = { $eval: async () => 'Draft Subject', $$eval: async () => [], innerHTML: async () => '<p>Pane-Rest</p>' };
    const page = makeBasePage({ waitForSelector: async (sel) => (sel.includes('Message body') ? null : readingPaneHandle) });

    await withFakeDom(paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(res.draft, true);
      assert.equal(res.renderStrategy, 'draft-card');
      assert.match(res.contentMarkdown, /Pane-Rest/, 'leerer draftBody faellt auf das Pane-HTML zurueck');
    });
  });

  test('Stapel mit gerissener Parent-Kette -> no-path statt Absturz', async () => {
    // 8580 (wahre Seite): Der Wrap haengt nicht mehr am Pane (parentElement
    //=null), obwohl der Stapel darueber gefunden wird — der Pfad-Walker
    // bricht mit reason no-path ab, das Rendering faellt zurueck.
    const client = new OwaClient('d-velop.de');
    const s1 = makeEl({ tagName: 'SPAN', innerText: D1 });
    const s2 = makeEl({ tagName: 'SPAN', innerText: D2 });
    const stack = makeEl({ children: [s1, s2] });
    const wrap = makeEl({ children: [stack] });
    const paneDom = makeEl({ attrs: { role: 'main' }, innerText: 'Pane', children: [wrap] });
    wrap.parentElement = null; // Kette kuenstlich reißen
    const readingPaneHandle = { $eval: async () => 'Thread', $$eval: async () => [], innerHTML: async () => '<p>Fallback nach no-path</p>' };
    const page = makeBasePage({ waitForSelector: async () => readingPaneHandle });

    await withFakeDom(paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(res.conversation, undefined, 'kein Karten-Stapel durchgekommen');
      assert.match(res.contentMarkdown, /Fallback nach no-path/);
    });
  });

  test('best.el ist das Pane selbst -> containerPath leer -> no-path', async () => {
    // 8584 (zweite Disjunktion): Der Stapel-Kandidat IST das Pane — der
    // Pfad-Walker laeuft nie, containerPath bleibt leer. Fake-DOM liefert
    // das Pane selbst als div-Kandidaten (realerweise via Portalsemantik
    // moeglich; hier per expliziter querySelectorAll-Erweiterung).
    const client = new OwaClient('d-velop.de');
    const k1 = makeEl({ tagName: 'SPAN', innerText: D1 });
    const k2 = makeEl({ tagName: 'SPAN', innerText: D2 });
    const paneDom = makeEl({ attrs: { role: 'main' }, innerText: 'Pane', children: [k1, k2] });
    paneDom.querySelectorAll = (sel) => [paneDom, ...matchTree(paneDom, sel, false)];
    const readingPaneHandle = { $eval: async () => 'Thread', $$eval: async () => [], innerHTML: async () => '<p>Pane nach self-path</p>' };
    const page = makeBasePage({ waitForSelector: async () => readingPaneHandle });

    await withFakeDom(paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(res.conversation, undefined);
      assert.match(res.contentMarkdown, /Pane nach self-path/);
    });
  });
});// =====================================================================
// Cluster B15 (2027-01-02): Zweiter Read (containerPath-Evaluate,
// src/owa.js 8680-8696) — Blankett-Zweige aus gaps-8:
//   - 8682: zweiter Read findet das Pane nicht mehr (no-reading-pane)
//   - 8686: Container-Pfad zeigt ins Leere (path-lost)
//   - 8689: Zielkarte fehlt im Container (card-lost)
//   - 8692 x2 + 8693 + 8694: Zielkarte hat leeren innerText/innerHTML
//     (beide || ''-Stufen der Signatur, Text- und HTML-Fallback)
// Mechanik: stateful page.evaluate-Stub — der zweite Read ist der einzige
// Evaluate-Aufruf mit Argument-Objekt {containerPath, domIndex}; Vor ihm
// wird das Fake-DOM passend zum Szenario mutiert (Re-Render-Simulation
// zwischen Stapel-Erkennung und Zielkarten-Read).
// =====================================================================
describe('Zweiter Read (containerPath): Blankett-Zweige (Cluster B15)', () => {
  const D3 = 'Gesendet: Tue 20 Oct 2026 08:00';

  function buildStack() {
    const card0 = makeEl({ tagName: 'SPAN', innerText: `${D1}\nAlte Nachricht`, innerHTML: '<p>Alte</p>' });
    const card1 = makeEl({ tagName: 'SPAN', innerText: `${D2}\nMittel Nachricht`, innerHTML: '<p>Mittel</p>' });
    const card2 = makeEl({ tagName: 'SPAN', innerText: `${D3}\nNeue Nachricht`, innerHTML: '<p>Neue</p>' });
    const stack = makeEl({ children: [card0, card1, card2] });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [stack] });
    return { paneDom, stack, cards: [card0, card1, card2] };
  }

  function makeScenarioPage({ paneDom, stack, cards }, mutate) {
    const readingPaneHandle = { $eval: async () => 'Thread', $$eval: async () => [], innerHTML: async () => '<p>Fallback-Pane</p>' };
    return makeBasePage({
      waitForSelector: async () => readingPaneHandle,
      evaluate: async (fn, ...args) => {
        const arg = args[0];
        const isSecondRead = arg && typeof arg === 'object' && 'containerPath' in arg;
        if (isSecondRead) mutate({ paneDom, stack, cards });
        return fn(...args);
      }
    });
  }

  test('zweiter Read: Pane weg -> no-reading-pane -> ehrlicher Ganz-Pane-Fallback', async () => {
    // 8682 (wahre Seite): Der zweite Read findet das Pane nicht mehr
    // (Re-Render between Reads). Er gibt found:false zurueck; das
    // Rendering faellt auf das Ganz-Pane-HTML zurueck.
    const client = new OwaClient('d-velop.de');
    const dom = buildStack();
    const page = makeScenarioPage(dom, () => {
      globalThis.document.querySelector = () => null;
    });

    await withFakeDom(dom.paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(res.renderStrategy, 'full-pane');
      assert.match(res.contentMarkdown, /Fallback-Pane/);
    });
  });

  test('zweiter Read: Kind-index fehlt im Pane -> path-lost -> Fallback', async () => {
    // 8686 (wahre Seite): Der gespeicherte Container-Pfad zeigt auf ein
    // Kind, das zwischen den Reads entfernt wurde.
    const client = new OwaClient('d-velop.de');
    const dom = buildStack();
    const page = makeScenarioPage(dom, ({ paneDom }) => {
      paneDom.children = [];
    });

    await withFakeDom(dom.paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(res.renderStrategy, 'full-pane', 'path-lost faellt auf das Ganz-Pane zurueck');
      assert.match(res.contentMarkdown, /Fallback-Pane/);
    });
  });

  test('zweiter Read: Zielkarte fehlt im Container -> card-lost -> Fallback', async () => {
    // 8689 (wahre Seite): Container vorhanden, aber die Zielkarte an
    // domIndex ist zwischen den Reads verschwunden.
    const client = new OwaClient('d-velop.de');
    const dom = buildStack();
    const page = makeScenarioPage(dom, ({ stack }) => {
      stack.children = [];
    });

    await withFakeDom(dom.paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(res.renderStrategy, 'full-pane', 'card-lost faellt auf das Ganz-Pane zurueck');
      assert.match(res.contentMarkdown, /Fallback-Pane/);
    });
  });

  test('zweiter Read: Karte mit leeren Text und HTML -> Signatur/Text/HTML-Faelle', async () => {
    // 8692 x2 + 8693 + 8694: Die Zielkarte hat zwischen den Reads ihren
    // Text verloren. Beide || ''-Stufen der Signatur, der Text- und der
    // HTML-Ausdruck laufen ueber ihre rechte Seite; leeres HTML laesst
    // den Konsistenz-Guard platzen -> Ganz-Pane-Fallback.
    const client = new OwaClient('d-velop.de');
    const dom = buildStack();
    const page = makeScenarioPage(dom, ({ cards }) => {
      for (const c of cards) {
        c.innerText = '';
        c.innerHTML = '';
      }
    });

    await withFakeDom(dom.paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(res.renderStrategy, 'full-pane', 'leere Zielkarte (html="")plausiert den Guard');
      assert.match(res.contentMarkdown, /Fallback-Pane/);
    });
  });
});

// =====================================================================
// Cluster B15b (2027-01-02): Karten-Kopfzeilen-Disjunktion im
// Stapel-Evaluate (src/owa.js 8597 + 8601) — gaps-8 anonymous_547:
//   - 8597 x3: die drei nicht-abgedeckten Alternativen der dateText-
//     Erkennung (compact-Wochenform, gepunktete Datumsform, Saved:-Praefix)
//   - 8601: Von:/From:-Zeile setzt `from`
// =====================================================================
describe('Karten-Kopfzeilen-Disjunktion: dateText-Formen + Von/From (Cluster B15b)', () => {
  test('compact-Wochenform, gepunktete Form und Saved:-Praefix setzen dateText; Von: setzt from', async () => {
    const client = new OwaClient('d-velop.de');
    const cardA = makeEl({ tagName: 'SPAN', innerText: 'Tue 6 Oct 2026 15:39\nInhalt A', innerHTML: '<p>A</p>' });
    const cardB = makeEl({ tagName: 'SPAN', innerText: '6. Oktober 2026 11:22\nInhalt B', innerHTML: '<p>B</p>' });
    const cardC = makeEl({ tagName: 'SPAN', innerText: 'Saved: 10:33\nInhalt C', innerHTML: '<p>C</p>' });
    const cardD = makeEl({ tagName: 'SPAN', innerText: 'Von: alice@example.com\nInhalt D', innerHTML: '<p>D</p>' });
    const stack = makeEl({ children: [cardA, cardB, cardC, cardD] });
    const paneDom = makeEl({ attrs: { role: 'main' }, children: [stack] });
    const readingPaneHandle = { $eval: async () => 'Thread', $$eval: async () => [], innerHTML: async () => '<p>Fallback</p>' };
    const page = makeBasePage({ waitForSelector: async () => readingPaneHandle });

    await withFakeDom(paneDom, async () => {
      const res = await client._renderReadingPane(page);
      assert.equal(res.conversation?.count, 4, 'alle 4 Karten zaehlen als Karten-Inhalt');
      const msgs = res.conversation.messages;
      const dateTexts = msgs.map((m) => m.dateText).filter(Boolean);
      assert.ok(dateTexts.some((d) => d.startsWith('Tue 6 Oct 2026')), 'compact-Wochenform -> dateText');
      assert.ok(dateTexts.some((d) => d.startsWith('6. Oktober 2026')), 'gepunktete Form -> dateText');
      assert.ok(dateTexts.some((d) => /^Saved:/i.test(d)), 'Saved:-Praefix -> dateText');
      assert.ok(msgs.some((m) => m.from && /^Von:/i.test(m.from)), 'Von:-Zeile -> from');
    });
  });
});