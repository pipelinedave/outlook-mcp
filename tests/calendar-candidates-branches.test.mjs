// Cluster B9 (2027-01-02): Header-Rollen- und Body-Heuristik-Zweige von
// collectCalendarCandidates (src/owa.js 1839-1988). Ziel-Records (gaps-6):
//   - 1894 (beide Seiten): isVisible-Filter der Rollen-Loop (banner/heading/h1/h2)
//   - 1896 (beide Seiten): isEventLabel-Skip in derselben Loop
//   - 1947: document.body?.innerText-Rechtsaste der Body-Heuristik
//   - 1953: Break bei 12 gesammelten Tages-Headern
// Die bestehenden Tests (tests/week-header-source.test.mjs) fahren ein
// Mini-DOM mit eigener Selektor-Engine, dessen Fixtures die Rollen-Loop
// (1893) nicht treffen — hier ein gezielter Fake-DOM, das evaluate
// laeuft im Node-Prozess gegen globalThis.document (wie Cluster B6).
import { test, describe, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { collectCalendarCandidates } from '../src/owa.js';

// --- Minimal-Fake-DOM: Tag + [attr] + [attr="wert"] + Komma-Listen ----------
// Selektoren mit Descendant-Chains ('[role="banner"] button') matchen
// bewusst NICHTS (zurueckgeben false) — die Ziellaeufe sind die
// einfachen Selektoren der Rollen-Loop und des body-Textpfads.
function simpleMatches(el, sel) {
  const s = String(sel).trim();
  if (!s) return false;
  if (s === '*') return true;
  const m = /^([a-zA-Z][\w-]*)?((?:\[[^\]]*\])*)$/.exec(s);
  if (!m) return false;
  const [, tag, attrBlock] = m;
  if (tag && String(el.tagName || '').toLowerCase() !== tag.toLowerCase()) return false;
  const attrRe = /\[([\w-]+)\s*(?:([*=]=)\s*"([^"]*)"\s*)?\]/g;
  let a;
  while ((a = attrRe.exec(attrBlock || '')) !== null) {
    const [, name, op, value] = a;
    const has = el.attrs && Object.prototype.hasOwnProperty.call(el.attrs, name);
    if (!op) { if (!has) return false; continue; }
    if (!has) return false;
    const actual = String(el.attrs[name]);
    if (op === '=' && actual !== value) return false;
    if (op === '*=' && actual.indexOf(value) < 0) return false;
  }
  return true;
}

const selectorMatches = (el, sel) =>
  String(sel).split(',').map((s) => s.trim()).filter(Boolean).some((alt) => simpleMatches(el, alt));

// attrs: Selektor-Matching; hidden: Sichtbarkeitsfaellung ueber computedStyle;
// innerText: Blatttext (1895-Rechtsaste, wenn kein aria-label).
const mkEl = ({ tag = 'DIV', attrs = {}, innerText = '', hidden = false }) => ({
  tagName: tag,
  attrs,
  innerText,
  offsetParent: hidden ? null : {}, // isVisible: offsetParent===null + nicht fixed -> unsichtbar
  getAttribute(name) {
    return Object.prototype.hasOwnProperty.call(this.attrs, name) ? this.attrs[name] : null;
  },
  getBoundingClientRect() { return { width: 120, height: 24, x: 0, y: 0, left: 0, top: 0 }; }
});

const mkDoc = (nodes, body) => ({
  body,
  querySelectorAll(sel) { return nodes.filter((el) => selectorMatches(el, sel)); }
});

const mkPage = () => ({
  async evaluate(fn, arg) { return fn(arg); }
});

const prevDoc = globalThis.document;
const prevWin = globalThis.window;

describe('collectCalendarCandidates: Rollen-Loop-Filter und Body-Heuristik (Cluster B9)', () => {
  before(() => {
    globalThis.window = {
      // hidden-Elemente bekommen display:none — isVisible-Sichtbarkeitsfilter.
      getComputedStyle: (el) => (el.hidden
        ? { display: 'none', visibility: 'visible', position: 'static' }
        : { display: 'block', visibility: 'visible', position: 'static' })
    };
  });
  after(() => {
    globalThis.document = prevDoc;
    globalThis.window = prevWin;
  });

  const withDoc = async (doc, fn) => {
    globalThis.document = doc;
    try { return await fn(); } finally { globalThis.document = prevDoc; }
  };

  test('Rollen-Loop: sichtbarer Banner + h1 ohne aria werden Header, Event-Label und hidden werden verworfen', async () => {
    const bannerVisible = mkEl({ tag: 'DIV', attrs: { role: 'banner', 'aria-label': 'September 2026' } });
    const bannerHidden = mkEl({ tag: 'DIV', attrs: { role: 'banner', 'aria-label': 'Geheim 2025' }, hidden: true });
    const headingEvent = mkEl({ tag: 'DIV', attrs: { role: 'heading', 'aria-label': 'Sync, 10:00 to 11:00, Monday, September 28, 2026, Busy' } });
    const h1NoAria = mkEl({ tag: 'H1', attrs: {}, innerText: 'Oktober 2026' });
    // 1894-Falsch (sichtbar) + 1896-Falsch (kein Event) fuer bannerVisible/h1NoAria;
    // 1894-Wahr (hidden -> continue) fuer bannerHidden; 1896-Wahr (Event -> continue).
    const r = await withDoc(mkDoc([bannerVisible, bannerHidden, headingEvent, h1NoAria], null),
      () => collectCalendarCandidates(mkPage()));
    assert.equal(r.collectError, undefined, 'evaluate ist durchgelaufen');
    assert.ok(r.headerTexts.includes('September 2026'), 'sichtbarer Banner-Header bleibt Kandidat');
    assert.ok(r.headerTexts.includes('Oktober 2026'), 'h1 ohne aria-label liefert innerText (1895-Rechtsaste)');
    assert.ok(!r.headerTexts.includes('Geheim 2025'), 'hidden-Element wird gefiltert (1894-Wahr-Seite)');
    assert.ok(!r.headerTexts.some((t) => /Sync, 10:00/.test(t)), 'Event-Label ist kein Header (1896-Wahr-Seite)');
  });

  test('Body-Heuristik: 12 eindeutige Wochentag-Zeilen gehen in dayHeaderTexts, danach Break', async () => {
    // 13 eindeutige 'Wochentag, N. Juni'-Zeilen + Rest: nach dem 12. Push
    // bricht 1953 ab — die 13. Zeile darf NICHT landen.
    const lines = [];
    for (let i = 1; i <= 13; i++) lines.push(`Montag, ${i}. Juni`);
    const body = { innerText: lines.join('\n') };
    const r = await withDoc(mkDoc([], body), () => collectCalendarCandidates(mkPage()));
    assert.equal(r.collectError, undefined);
    assert.equal(r.dayHeaderTexts.length, 12, 'Cap bei 12 Tages-Headern (1953-Break)');
    assert.ok(r.dayHeaderTexts.includes('Montag, 1. Juni'), '1947-Rechtsaste: body.innerText wird gesampelt');
    assert.ok(r.dayHeaderTexts.includes('Montag, 12. Juni'));
    assert.ok(!r.dayHeaderTexts.includes('Montag, 13. Juni'), 'nach dem Break wird nicht mehr gesammelt');
  });

  test('Body-Heuristik ohne body: leerer String statt Throw (1947-Linksaste)', async () => {
    const r = await withDoc(mkDoc([], null), () => collectCalendarCandidates(mkPage()));
    assert.equal(r.collectError, undefined);
    assert.deepEqual(r.dayHeaderTexts, [], 'kein body -> keine Tages-Header, kein Fehler');
  });
});