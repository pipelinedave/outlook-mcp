// Integrationstest: Wochen-Kalender-DOM-Extraktoren aus src/owa.js gegen echte
// Chromium-Seite (lokale HTML-Fixtures, kein Live-Outlook, kein Login).
// Deckt die evaluate-Callbacks von collectCalendarCandidates /
// collectCalendarEventLabels / readRenderedCalendarWeek ab, die in der
// Node-Unit-Schicht nur ueber das Fake-DOM laufen.
import { test, describe, before, after } from 'node:test';
import assert from 'node:assert/strict';
import {
  readRenderedCalendarWeek,
  collectCalendarEventLabels,
  collectCalendarDiagnostics,
  isHeaderReadVerified
} from '../../src/owa.js';
import { launchBrowser, openFixture } from './helpers/browser.mjs';

// Wochen-Kopf wie OWA (Datumsbereich im banner, Nav-Buttons, Ansichtsumschalter).
const WEEK_HEAD = `
  <div role="banner">
    <button aria-label="Go to previous week 21 September – 27 September, 2026">prev</button>
    <button aria-label="28 September – 4 October, 2026, Jump to a specific date or date range.">28 September – 4 October, 2026</button>
    <button aria-label="Go to next week 5 October – 11 October, 2026">next</button>
    <button>Work week</button>
  </div>`;

const EVENTS = `
  <div role="button" aria-label="TeamSync, 10:00 to 11:00, Monday, September 28, 2026, Busy">TeamSync</div>
  <div role="button" aria-label="Urlaub, all day event, Tuesday, September 29, 2026, Free">Urlaub</div>
  <div role="button" aria-label="Working location, all day event, Wednesday, September 30, 2026">Ort</div>`;

const WEEK_FIXTURE = `<!doctype html><html><body>${WEEK_HEAD}
  <div role="grid">
    <div role="columnheader" aria-label="Monday, September 28">Mo</div>
    <div role="columnheader">Tue, September 29</div>
  </div>
  ${EVENTS}
</body></html>`;

// Ohne sichtbaren Header (nur Event-Chips): Event-Knoten vorhanden, Header fehlt.
const EVENTS_ONLY_FIXTURE = `<!doctype html><html><body>${EVENTS}</body></html>`;

// Leerer Kalender-Tab: weder Header noch Events.
const EMPTY_FIXTURE = `<!doctype html><html><body><p>Lade…</p></body></html>`;

// Unsichtbare Knoten (display:none, hidden, 0x0) duerfen NICHT gezaehlt werden.
const HIDDEN_FIXTURE = `<!doctype html><html><body>
  <div role="heading" style="display:none">28 September – 4 October, 2026</div>
  <div role="heading" style="visibility:hidden">5 October – 11 October, 2026</div>
  <div role="button" style="width:0;height:0" aria-label="Versteckt, 09:00 to 10:00, Monday, September 28, 2026, Busy">versteckt</div>
  <div role="button" aria-label="Sichtbar, 11:00 to 12:00, Monday, September 28, 2026, Busy">sichtbar</div>
</body></html>`;

// Lade-Indikator und Wochenraster ohne Events (Grid da, aber leer).
const LOADING_FIXTURE = `<!doctype html><html><body>${WEEK_HEAD}
  <div role="progressbar" aria-label="Loading">lädt</div>
</body></html>`;

describe('readRenderedCalendarWeek (echter DOM)', () => {
  let browser;
  before(async () => { browser = await launchBrowser(); });
  after(async () => { await browser?.close(); });

  test('liest die angezeigte Woche aus dem Banner-Header (verifiziert)', async () => {
    const { context, page } = await openFixture(browser, WEEK_FIXTURE);
    try {
      const r = await readRenderedCalendarWeek(page);
      assert.equal(r.startDate, '2026-09-28', 'Montag der angezeigten Woche');
      assert.equal(r.endDate, '2026-10-04');
      assert.equal(isHeaderReadVerified(r), true, 'gelesener Header = Nachweis');
      assert.equal(r.readError, undefined);
    } finally {
      await context.close();
    }
  });

  test('Fixture ohne jeden Header -> keine Woche, kein Nachweis', async () => {
    const { context, page } = await openFixture(browser, EMPTY_FIXTURE);
    try {
      const r = await readRenderedCalendarWeek(page);
      assert.equal(r.startDate ?? null, null);
      assert.equal(isHeaderReadVerified(r), false);
    } finally {
      await context.close();
    }
  });

  test('display:none/visibility:hidden/0x0-Header werden ignoriert', async () => {
    const { context, page } = await openFixture(browser, HIDDEN_FIXTURE);
    try {
      const r = await readRenderedCalendarWeek(page);
      assert.equal(r.startDate ?? null, null, 'versteckte Header erzeugen keine Woche');
    } finally {
      await context.close();
    }
  });

  test('Nav-Buttons allein ergeben KEINEN verifizierten Header', async () => {
    const html = `<!doctype html><html><body><div role="banner">
      <button aria-label="Go to next week 5 October – 11 October, 2026">next</button>
    </div></body></html>`;
    const { context, page } = await openFixture(browser, html);
    try {
      const r = await readRenderedCalendarWeek(page);
      assert.equal(isHeaderReadVerified(r), false, 'Navigations-Ziel ist kein Nachweis');
    } finally {
      await context.close();
    }
  });
});

describe('collectCalendarEventLabels (echter DOM)', () => {
  let browser;
  before(async () => { browser = await launchBrowser(); });
  after(async () => { await browser?.close(); });

  test('sammelt Event-Labels der Zielwoche und zaehlt Event-Knoten', async () => {
    const { context, page } = await openFixture(browser, WEEK_FIXTURE);
    try {
      const r = await collectCalendarEventLabels(page, { weekStartIso: '2026-09-28' });
      assert.ok(r.eventElementsFound >= 2, 'mind. 2 Event-Knoten gefunden');
      assert.ok(r.labels.some((l) => /TeamSync/.test(l.text || l)), 'TeamSync-Label gelesen');
    } finally {
      await context.close();
    }
  });

  test('ohne Events: eventElementsFound 0, keine Labels', async () => {
    const { context, page } = await openFixture(browser, EMPTY_FIXTURE);
    try {
      const r = await collectCalendarEventLabels(page, { weekStartIso: '2026-09-28' });
      assert.equal(r.eventElementsFound, 0);
      assert.deepEqual(r.labels, []);
    } finally {
      await context.close();
    }
  });

  test('unsichtbare Event-Knoten zaehlen NICHT als gesehen', async () => {
    const { context, page } = await openFixture(browser, HIDDEN_FIXTURE);
    try {
      const r = await collectCalendarEventLabels(page, { weekStartIso: '2026-09-28' });
      assert.ok(!r.labels.some((l) => /versteckt/i.test(l.text || l)), 'versteckter Knoten nicht gelesen');
      assert.ok(r.labels.some((l) => /sichtbar/i.test(l.text || l)), 'sichtbarer Knoten gelesen');
    } finally {
      await context.close();
    }
  });

  test('Lade-Indikator wird als loading markiert', async () => {
    const { context, page } = await openFixture(browser, LOADING_FIXTURE);
    try {
      const r = await collectCalendarEventLabels(page, { weekStartIso: '2026-09-28' });
      assert.equal(r.loading === true, true, 'Lade-Zustand erkannt');
    } finally {
      await context.close();
    }
  });

  test('Diagnostik-Sammler liefert Struktur auch ohne Kalender', async () => {
    const { context, page } = await openFixture(browser, EMPTY_FIXTURE);
    try {
      const d = await collectCalendarDiagnostics(page);
      assert.ok(d && typeof d === 'object', 'Diagnostik-Objekt');
    } finally {
      await context.close();
    }
  });
});
