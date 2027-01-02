// Cluster B12 (2027-01-02): Helfer des Struktur-Kollektors in
// collectCalendarEventLabels (src/owa.js 2078-2185) — die Toleranz- und
// Klassifizierungszweige, die bisherige Tests NICHT treffen:
//   - describe (2110): Catch-Zweige fuer offsetParent/attributes/className/
//     tagName/innerText (2113/2123/2125/2127/2129) + data-ternary (2137)
//   - hasAttr (2081): hasAttribute-Function-Pfad (2083), Catch (2084),
//     Attribut-Listen-Fallback (2088) und Catch (2089)
//   - hasDataAttr (2092): Daten-Attribut-Loop (2096) und Catch (2097)
//   - safeAttr (2078): getAttribute fehlt (falsy) und wirft (Catch)
//   - rectOf (2100): rect null (2103) und Catch (2105)
//   - loadHit (2167): Text-Treffer (2171) und data-Loop (2174)
//   - noteLoading (2180): cls-ternary beide Seiten + rect.top-Pfad (2182)
// UNERREICHBAR (bewusst nicht versucht): noteLoading 2182-Rechtsasta
//   'node.rect ? node.rect.top : null' mit rect=null — noteLoading wird nur
//   aus consume (2288) und Struktur-Scan (2255) aufgerufen, BEIDE formern
//   ueber areaOf(r)=true (2284/2249), also ist node.rect dort immer gesetzt.
// Die evaluate-Callbacks laufen ECHT in Node gegen ein Mini-Fake-DOM
// (globalThis.document), wie Cluster B6/B8/B9/B11.
import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { collectCalendarEventLabels } from '../src/owa.js';

const EVENT_LABEL = 'Block, 13:00 to 18:30, Wednesday, September 30, 2026, Busy';

const fakePage = { evaluate: async (fn, arg) => fn(arg) };

const prevDoc = globalThis.document;
const withDoc = async (doc, fn) => {
  globalThis.document = doc;
  try { return await fn(); } finally { globalThis.document = prevDoc; }
};

// Selector-Map + '*' als Voll-Liste; unbekannte Selektoren (z.B. Tages-Header)
// liefern bewusst leer, damit region=null bleibt und der Struktur-Scan ruht.
const mkDoc = (bySelector) => ({
  querySelectorAll(sel) {
    if (sel === '*') return bySelector.all || [];
    return bySelector[sel] || [];
  }
});

const validRect = () => ({ x: 10, y: 20, left: 10, top: 20, width: 120, height: 24 });

describe('collectCalendarEventLabels: describe() toleriert kaputte Knoten', () => {
  test('offsetParent/attributes/className/tagName/innerText werfen -> Catch-Zweige, data=null', async () => {
    const elBroken = {
      getAttribute: (n) => (n === 'aria-label' ? EVENT_LABEL : null),
      getBoundingClientRect: () => validRect(),
      get offsetParent() { throw new Error('kein offsetParent'); },
      get attributes() { throw new Error('keine attributes'); },
      get className() { throw new Error('kein className'); },
      get tagName() { throw new Error('kein tagName'); },
      get innerText() { throw new Error('kein innerText'); }
    };
    const doc = mkDoc({
      '[role="button"][aria-label]': [elBroken],
      all: [elBroken]
    });
    const res = await withDoc(doc, () => collectCalendarEventLabels(fakePage));
    assert.equal(res.collectError, null);
    assert.equal(res.eventElementsFound, 1, 'aria-label traegt das Event trotz kaputter Property-Zugriffe');
    assert.deepEqual(res.labels, [EVENT_LABEL]);
  });
});

describe('collectCalendarEventLabels: hasAttr ueber die Quellen-Leiter (title-Schritt)', () => {
  test('hasAttribute-Function, Attribut-Listen-Fallback und beide Catch-Zweige', async () => {
    const elTitleFn = {
      getAttribute: (n) => (n === 'title' ? EVENT_LABEL : null),
      hasAttribute: (n) => n === 'title',
      getBoundingClientRect: () => validRect(),
      offsetParent: null,
      className: '',
      tagName: 'DIV',
      innerText: ''
    };
    const elTitleAttrs = {
      getAttribute: (n) => (n === 'title' ? EVENT_LABEL : null),
      getBoundingClientRect: () => validRect(),
      offsetParent: null,
      attributes: { length: 1, 0: { name: 'title', value: '' } },
      className: '',
      tagName: 'DIV',
      innerText: ''
    };
    const elTitleThrows = {
      getAttribute: (n) => (n === 'title' ? EVENT_LABEL : null),
      hasAttribute: () => { throw new Error('kein hasAttribute'); },
      getBoundingClientRect: () => validRect(),
      offsetParent: null,
      className: '',
      tagName: 'DIV',
      innerText: ''
    };
    const elAttrsThrows = {
      getAttribute: (n) => (n === 'title' ? EVENT_LABEL : null),
      getBoundingClientRect: () => validRect(),
      offsetParent: null,
      get attributes() { throw new Error('keine attributes'); },
      className: '',
      tagName: 'DIV',
      innerText: ''
    };
    const doc = mkDoc({
      '[role="button"][aria-label]': [],
      '[aria-label]': [],
      all: [elTitleFn, elTitleAttrs, elTitleThrows, elAttrsThrows]
    });
    const res = await withDoc(doc, () => collectCalendarEventLabels(fakePage));
    assert.equal(res.collectError, null);
    assert.equal(res.sourceUsed, 'title', 'die title-Quelle ist die erste mit Treffer');
    assert.equal(res.selectorUsed, '(struktur:title)');
    assert.deepEqual(res.labels, [EVENT_LABEL], 'dedupe: beide Treffer tragen dasselbe Label');
  });
});

describe('collectCalendarEventLabels: hasDataAttr ueber die Quellen-Leiter (data-attr-Schritt)', () => {
  test('data-* Loop, fehlende attributes und Catch; kein Treffer -> ehrliche Leiter-Erschoepfung', async () => {
    const elDataConvid = {
      getAttribute: () => null,
      getBoundingClientRect: () => validRect(),
      offsetParent: null,
      attributes: { length: 1, 0: { name: 'data-convid', value: 'AAMkABC' } },
      className: 'grid-item',
      tagName: 'DIV',
      innerText: ''
    };
    const elAttrsNull = {
      getAttribute: () => null,
      getBoundingClientRect: () => validRect(),
      offsetParent: null,
      className: '',
      tagName: 'DIV',
      innerText: ''
    };
    const elDataThrows = {
      getAttribute: () => null,
      getBoundingClientRect: () => validRect(),
      offsetParent: null,
      get attributes() { throw new Error('keine attributes'); },
      className: '',
      tagName: 'DIV',
      innerText: ''
    };
    const elDataTenant = {
      getAttribute: () => null,
      getBoundingClientRect: () => validRect(),
      offsetParent: null,
      attributes: { length: 2, 0: { name: 'role', value: 'button' }, 1: { name: 'data-tenant', value: null } },
      className: '',
      tagName: 'DIV',
      innerText: ''
    };
    const doc = mkDoc({
      '[role="button"][aria-label]': [],
      '[aria-label]': [],
      all: [elDataConvid, elAttrsNull, elDataThrows, elDataTenant]
    });
    const res = await withDoc(doc, () => collectCalendarEventLabels(fakePage));
    assert.equal(res.collectError, null);
    assert.equal(res.eventElementsFound, 0, 'data-Werte sind keine Event-Signaturen');
    assert.equal(res.selectorUsed, '(keine-quelle-mit-treffer)');
    assert.deepEqual(res.sourceTried.map((s) => s.source), ['aria-label', 'aria-label', 'title', 'data-attr', 'text']);
  });
});

describe('collectCalendarEventLabels: rectOf/safeAttr/loadHit/noteLoading', () => {
  test('rect-null/rect-wirft zaehlen zu hiddenCount; Lade-Indikatoren werden abgefangen', async () => {
    const elRectNull = {
      getAttribute: (n) => (n === 'aria-label' ? EVENT_LABEL : null),
      getBoundingClientRect: () => null
    };
    const elRectThrows = {
      getAttribute: () => null,
      getBoundingClientRect: () => { throw new Error('kein rect'); }
    };
    const elLoadingText = {
      getAttribute: (n) => (n === 'aria-label' ? 'Loading...' : null),
      getBoundingClientRect: () => validRect(),
      offsetParent: null,
      className: '',
      tagName: 'DIV',
      innerText: ''
    };
    const elLoadingData = {
      getAttribute: () => null,
      getBoundingClientRect: () => validRect(),
      offsetParent: null,
      attributes: { length: 1, 0: { name: 'data-loading-state', value: 'x' } },
      className: '',
      tagName: 'DIV',
      innerText: ''
    };
    const elLoadingCls = {
      getAttribute: () => null,
      getBoundingClientRect: () => validRect(),
      offsetParent: null,
      className: 'ms-Spinner',
      tagName: 'DIV',
      innerText: ''
    };
    // Kein getAttribute: safeAttr-Falsy-Seite (2078); gueltiges rect, damit
    // der Textpfad (innerText) statt dem rect-Catch laeuft.
    const elNoGetAttr = {
      getBoundingClientRect: () => validRect(),
      offsetParent: null,
      className: '',
      tagName: 'DIV',
      innerText: 'Rauschen'
    };
    // getAttribute wirft: safeAttr-Catch (2078).
    const elAttrThrows = {
      getAttribute: () => { throw new Error('kein getAttribute'); },
      getBoundingClientRect: () => validRect(),
      offsetParent: null,
      className: '',
      tagName: 'DIV',
      innerText: ''
    };
    const doc = mkDoc({
      '[role="button"][aria-label]': [elRectNull, elRectThrows, elLoadingText, elLoadingData, elLoadingCls],
      all: [elRectNull, elRectThrows, elLoadingText, elLoadingData, elLoadingCls, elNoGetAttr, elAttrThrows]
    });
    const res = await withDoc(doc, () => collectCalendarEventLabels(fakePage));
    assert.equal(res.collectError, null);
    assert.equal(res.hiddenCount, 2, 'rect-null und rect-wirft sind unsichtbar (2284)');
    assert.equal(res.eventElementsFound, 0, 'Lade-Indikatoren sind nie Events');
    assert.equal(res.loading, true);
    assert.deepEqual(
      res.loadingIndicators.map((l) => l.label),
      ['DIV', 'ms-Spinner'],
      'cls-leer faellt auf den Tag zurueck; dedupe ueber das Label'
    );
    assert.ok(res.loadingIndicators.every((l) => l.reason === 'load-indicator'));
  });
});