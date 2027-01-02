// Cluster B6 (2027-01-02): Blankett- und Konflikt-Zweige der MONATS-Extraktoren
// in src/owa.js (readRenderedMonthView, collectMonthCalendarLabels,
// clickMonthNavButton, clickMonthOverflowMarker). Die bestehenden Tests
// (calendar-month*.test.mjs, integration/calendar-month-*.test.mjs) decken den
// Happy-Path; hier die Zweige, die nur mit gezielten Fake-DOM-Zuständen
// erreichbar sind:
//   - evaluate liefert null (Transport-Leerstand) -> pick(null) und die
//     || []-Rechtsaste der Kandidatenlisten (2677, 2689-2691)
//   - Container mit Kindern (kein Blatt-Text) -> continue (2654)
//   - nackter "Monatname Jahr"-Text ohne Header-Rolle -> Fallback-Push (2669)
//     und Text OHNE Monatsmuster -> keine Header-Kandidatur (2669-Falsch)
//   - werfendes getAttribute -> collectError -> readError (2671-2672)
//   - Geist-Label (Attribut zwischen Scan und Read weg) -> norm(null) (2707,
//     2738, 2757) und continue (2714)
//   - Truncation-Marker, Nicht-Event, Event ohne Datum, Dedupe (2715-2725)
//   - max-Limit-Break (2728)
//   - Klick wirft -> catch-Seite (2743, 2763); fehlender Button -> false (2746)
//   - Overflow-Marker mit fremuem/gleicheem Ziel (2762)
// Die page.evaluate-Callbacks laufen HIER im Node-Prozess gegen ein Fake-DOM
// (globalThis.document) — damit zaehlen ihre Zweige in node.lcov, ohne dass
// die Browser-Coverage-Zuordnung dazwischenfunct.
import { test, describe, before, after } from 'node:test';
import assert from 'node:assert/strict';
import {
  readRenderedMonthView,
  collectMonthCalendarLabels,
  clickMonthNavButton,
  clickMonthOverflowMarker
} from '../src/owa.js';

// --- Minimal-Fake-DOM -------------------------------------------------------
// Unterstuetzt die Selektoren der Monats-Extraktoren: Tag-Namen, [attr]
// (Blank-Attribut = Attribut vorhanden), [attr="wert"] (Gleichheit),
// Komma-Listen. Kein Descendant-Chain noetig (alle Selektoren sind einfach).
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

// attrs bestimmt, ob der Selektor matcht; getAttr ueberschreibt das Lesen
// (null = Attribut zwischen Scan und Read verschwunden; throw = kaputer Knoten).
const mkEl = ({ tag = 'DIV', attrs = {}, text = '', children = [], getAttr = null, click = null, textContentOverride = null, matches = null }) => ({
  tagName: tag,
  attrs,
  children,
  innerText: text,
  get textContent() { return textContentOverride !== null ? textContentOverride : this.innerText; },
  matches(sel) { return matches ? matches(sel) : false; },
  getAttribute(name) {
    if (getAttr) return getAttr(name);
    return this.attrs[name] !== undefined ? this.attrs[name] : null;
  },
  click() {
    if (click) return click();
    this.clicked = (this.clicked || 0) + 1;
  }
});

const mkDoc = (nodes) => ({
  querySelectorAll(sel) { return nodes.filter((el) => selectorMatches(el, sel)); }
});

const mkPage = (doc) => ({
  async evaluate(fn, arg) { return fn(arg); }
});

const prevDoc = globalThis.document;
describe('Monats-Extraktoren: Blankett- und Konflikt-Zweige (Cluster B6)', () => {
  before(() => {
    globalThis.window = { getComputedStyle: () => ({ display: 'block', visibility: 'visible', position: 'static' }) };
  });
  after(() => {
    globalThis.document = prevDoc;
  });

  const withDoc = async (doc, fn) => {
    globalThis.document = doc;
    try { return await fn(); } finally { globalThis.document = prevDoc; }
  };

  // -----------------------------------------------------------------------
  test('readRenderedMonthView: evaluate liefert null -> leere Listen, readError no-displayed-month-header', async () => {
    // Transport-Leerstand: collected = null -> pick(null) laeuft ueber die
    // || []-Rechtsast (2677) und alle Kandidatenlisten fallen auf [] zurueck
    // (2689-2691); der Fehlergrund waere sonst unsichtbar.
    const page = { async evaluate() { return null; } };
    const r = await readRenderedMonthView(page);
    assert.equal(r.month, null);
    assert.equal(r.source, null);
    assert.equal(r.readError, 'no-displayed-month-header');
    assert.deepEqual(r.headerCandidates, []);
    assert.deepEqual(r.pickerCandidates, []);
    assert.deepEqual(r.candidates, []);
  });

  test('readRenderedMonthView: Container mit Kindern uebersprungen; nackter Monatsname wird Fallback-Header', async () => {
    // <div> ohne aria-label MIT Kindern -> continue (2654): Container-Texte
    // duerfen keine Kandidaten sein. Der blinde <span> ohne aria-label liefert
    // t ueber die ||-Rechtsast (2655) und landet ueber das EIN-Monats-Muster
    // (2669) als displayed-header. Der zweite <span> hat innerText leer und
    // trägt den Text nur in textContent -> die rechte AST von
    // `el.innerText || el.textContent`. "TeamSync" ist weder Header-Muster
    // noch Monats-Muster -> bleibt Kandidat, kein Header (2669-Falsch-Seite).
    const spanMonth = mkEl({ tag: 'SPAN', attrs: {}, text: 'Oktober 2026' });
    const spanTextContent = mkEl({ tag: 'SPAN', attrs: {}, text: '', textContentOverride: 'November 2026' });
    const spanNoise = mkEl({ tag: 'SPAN', attrs: {}, text: 'TeamSync' });
    const divContainer = mkEl({ tag: 'DIV', attrs: {}, text: 'Oktober 2026', children: [spanMonth, spanNoise] });
    const r = await withDoc(mkDoc([divContainer, spanMonth, spanTextContent, spanNoise]), () =>
      readRenderedMonthView(mkPage()));
    assert.equal(r.month, 10, 'nackter Monatsname als Header erkannt (erster Kandidat wins)');
    assert.equal(r.year, 2026);
    assert.equal(r.source, 'displayed-header');
    // Erfolgs-Objekt traegt keine Kandidatenliste — der belegte Monat selbst
    // ist der Nachweis, dass der Container uebersprungen und der Blatt-Text
    // (statt des Rauschens "TeamSync") gelesen wurde.
    assert.equal(r.startDate, '2026-10-01');
    assert.equal(r.endDate, '2026-10-31');
  });

  test('readRenderedMonthView: werfendes getAttribute -> collectError wird als readError gemeldet', async () => {
    // Ein kaputter Knoten wirft innerhalb des Scan-Try -> collectError (2671)
    // statt eines unklaren "nichts gelesen"-Befunds.
    const broken = mkEl({ tag: 'SPAN', attrs: { 'aria-label': 'x' }, getAttr: () => { throw new Error('dom-boom'); } });
    const r = await withDoc(mkDoc([broken]), () => readRenderedMonthView(mkPage()));
    assert.equal(r.month, null);
    assert.equal(r.readError, 'dom-boom', 'der Scan-Fehler wird ehrlich gemeldet');
    assert.deepEqual(r.headerCandidates, []);
  });

  test('readRenderedMonthView: H1 mit Jahr wird ueber die Matches-Disjunktion als Header erkannt', async () => {
    // Cluster B12c (2667): 'Dezember 2026' trifft weder das Header-Woerter-
    // noch das Kalender-Muster; nur die dritte Disjunktion
    // (el.matches('h1, h2, [role="heading"]') && \b\d{4}\b) macht den H1
    // zum displayed-header.
    const h1 = mkEl({ tag: 'H1', attrs: {}, text: 'Dezember 2026', matches: (sel) => /\bh1\b/.test(String(sel)) });
    const r = await withDoc(mkDoc([h1]), () => readRenderedMonthView(mkPage()));
    assert.equal(r.month, 12, 'Dezember (1-basiert wie Oktober=10 im B6-Test)');
    assert.equal(r.year, 2026);
    assert.equal(r.source, 'displayed-header');
    assert.equal(r.startDate, '2026-12-01');
    assert.equal(r.endDate, '2026-12-31');
  });

  test('readRenderedMonthView: throw ohne message faellt auf String(e) zurueck', async () => {
    // Cluster B12c (2672-Rechtsast): der Melder nutzt
    // String((e && e.message) || e) — wirft ein Object OHNE message, geht
    // die ||-Rechtsaste auf String(e) = '[object Object]'.
    const broken = mkEl({ tag: 'SPAN', attrs: { 'aria-label': 'x' }, getAttr: () => { throw {}; } });
    const r = await withDoc(mkDoc([broken]), () => readRenderedMonthView(mkPage()));
    assert.equal(r.month, null);
    assert.equal(r.readError, '[object Object]', 'der fehlerhafte Wurf wird als String durchgereicht');
  });

  // -----------------------------------------------------------------------
  test('collectMonthCalendarLabels: Geist-, Marker-, Nicht-Event-, Datum-und-Dupes-Zweige', async () => {
    // Geist-Label (getAttribute -> null): norm(null) (2707) -> continue (2714).
    // "+3 more events": Truncation-Marker (2715-2717), kein Event.
    // "Go to next month": kein Zeitfenster -> ist kein Event (2720).
    // "Kein Datum, 09:00 to 10:00, Busy": Event-Knoten OHNE Datum -> zaehlt
    // als gefundener Event-Knoten (eventNodesFound), wird aber nicht
    // gelabelt (2724).
    // Duplikat: zweiter gleich Label -> Dedupe (2725).
    const ghost = mkEl({ tag: 'DIV', attrs: { 'aria-label': 'urspruenglich' }, getAttr: () => null });
    const marker = mkEl({ tag: 'DIV', attrs: { 'aria-label': '+3 more events' } });
    const nav = mkEl({ tag: 'DIV', attrs: { 'aria-label': 'Go to next month' } });
    const noDate = mkEl({ tag: 'DIV', attrs: { 'aria-label': 'Kein Datum, 09:00 to 10:00, Busy' } });
    const dup = mkEl({ tag: 'DIV', attrs: { 'aria-label': 'Dup, 09:00 to 10:00, Monday, December 7, 2026, Busy' } });
    const dup2 = mkEl({ tag: 'DIV', attrs: { 'aria-label': 'Dup, 09:00 to 10:00, Monday, December 7, 2026, Busy' } });
    const ok = mkEl({ tag: 'DIV', attrs: { 'aria-label': 'Sync, 10:00 to 11:00, Monday, December 7, 2026, Busy' } });
    const res = await withDoc(mkDoc([ghost, marker, nav, noDate, dup, dup2, ok]), () =>
      collectMonthCalendarLabels(mkPage()));
    assert.deepEqual(res.labels, [
      'Dup, 09:00 to 10:00, Monday, December 7, 2026, Busy',
      'Sync, 10:00 to 11:00, Monday, December 7, 2026, Busy'
    ], 'Duplikat nur einmal, Datum-los nicht gelabelt');
    assert.deepEqual(res.truncationMarkers, ['+3 more events']);
    assert.equal(res.eventNodesFound, 4, 'noDate + dup + dup2 + ok zaehlen als Event-Knoten');
    assert.equal(res.collectError, null);
  });

  test('collectMonthCalendarLabels: max-Limit bricht nach dem ersten Label ab', async () => {
    const a = mkEl({ tag: 'DIV', attrs: { 'aria-label': 'A, 09:00 to 10:00, Monday, December 7, 2026, Busy' } });
    const b = mkEl({ tag: 'DIV', attrs: { 'aria-label': 'B, 11:00 to 12:00, Monday, December 7, 2026, Busy' } });
    const res = await withDoc(mkDoc([a, b]), () => collectMonthCalendarLabels(mkPage(), { max: 1 }));
    assert.equal(res.labels.length, 1, 'Cap-respektierendes Abbrechen (2728)');
    assert.equal(res.labels[0], 'A, 09:00 to 10:00, Monday, December 7, 2026, Busy');
    assert.equal(res.eventNodesFound, 1, 'der abgebrochene Knoten wird nicht mal zaehlt');
  });

  // -----------------------------------------------------------------------
  test('clickMonthNavButton: Klick wirkt; Gegenrichtung fehlt; Klickfehler; Geist-Label', async () => {
    // Wirksamer Klick (try-Seite, 2743).
    const nextBtn = mkEl({ tag: 'BUTTON', attrs: { 'aria-label': 'Go to next month' } });
    const doc = mkDoc([nextBtn]);
    assert.equal(await withDoc(doc, () => clickMonthNavButton(mkPage(), 'next')), true);
    assert.equal(nextBtn.clicked, 1, 'der Klick ist ausgefuehrt');
    // Direction 'previous' findet keinen matching Button -> false (2746).
    assert.equal(await withDoc(doc, () => clickMonthNavButton(mkPage(), 'previous')), false);
    // Werfender Klick -> catch-Seite (2743) -> false, kein Wurf nach aussen.
    const broken = mkEl({ tag: 'BUTTON', attrs: { 'aria-label': 'Go to next month' }, click: () => { throw new Error('click-boom'); } });
    assert.equal(await withDoc(mkDoc([broken]), () => clickMonthNavButton(mkPage(), 'next')), false);
    // Geist-Label: Attribut beim Lesen weg -> norm(null) (2738) -> kein Treffer.
    const ghost = mkEl({ tag: 'BUTTON', attrs: { 'aria-label': 'x' }, getAttr: () => null });
    assert.equal(await withDoc(mkDoc([ghost]), () => clickMonthNavButton(mkPage(), 'next')), false);
  });

  test('clickMonthOverflowMarker: Ziel-Vertrag, fremdes Ziel, Klickfehler, Geist-Label', async () => {
    // Ohne Ziel (want null/leer): erster Marker wird geklickt (2762-Falsch,
    // 2763-try).
    const m1 = mkEl({ tag: 'DIV', attrs: { 'aria-label': '+3 more events' } });
    assert.equal(await withDoc(mkDoc([m1]), () => clickMonthOverflowMarker(mkPage(), null)), true);
    assert.equal(m1.clicked, 1);
    // Fremdes Ziel: Marker existiert, nennt aber ein ANDERES Label -> continue
    // (2762-Wahr-Seite), Schleifen-Ende -> false (2764).
    const m2 = mkEl({ tag: 'DIV', attrs: { 'aria-label': 'Weitere Termine' } });
    assert.equal(await withDoc(mkDoc([m2]), () => clickMonthOverflowMarker(mkPage(), '+3 more events')), false);
    assert.ok(!m2.clicked, 'fremdes Ziel wird NICHT geklickt');
    // Gleiches Ziel -> Klick.
    const m3 = mkEl({ tag: 'DIV', attrs: { 'aria-label': '+3 more events' } });
    assert.equal(await withDoc(mkDoc([m3]), () => clickMonthOverflowMarker(mkPage(), '+3 more events')), true);
    assert.equal(m3.clicked, 1);
    // Werfender Klick -> catch (2763) -> false.
    const m4 = mkEl({ tag: 'DIV', attrs: { 'aria-label': '+2 more events' }, click: () => { throw new Error('click-boom'); } });
    assert.equal(await withDoc(mkDoc([m4]), () => clickMonthOverflowMarker(mkPage(), '+2 more events')), false);
    // Geist-Label -> norm(null) (2757) -> !al -> continue (2761).
    const ghost = mkEl({ tag: 'DIV', attrs: { 'aria-label': 'x' }, getAttr: () => null });
    assert.equal(await withDoc(mkDoc([ghost]), () => clickMonthOverflowMarker(mkPage(), null)), false);
    // Kein Marker im DOM -> false.
    const plain = mkEl({ tag: 'DIV', attrs: { 'aria-label': 'Sync, 10:00 to 11:00, Monday, December 7, 2026, Busy' } });
    assert.equal(await withDoc(mkDoc([plain]), () => clickMonthOverflowMarker(mkPage(), null)), false);
  });
});
