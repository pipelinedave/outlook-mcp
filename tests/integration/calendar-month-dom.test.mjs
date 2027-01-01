// Integrationstest: Monatsansicht-DOM-Helfer aus src/owa.js gegen echte Chromium-Seite.
import { test, describe, before, after } from 'node:test';
import assert from 'node:assert/strict';
import {
  readRenderedMonthView,
  collectMonthCalendarLabels,
  clickMonthNavButton,
  clickMonthOverflowMarker
} from '../../src/owa.js';
import { launchBrowser, openFixture } from './helpers/browser.mjs';

const MONTH_FIXTURE = `<!doctype html><html><body>
  <h1 aria-label="December 2026, Jump to a specific date or date range.">December 2026</h1>
  <button aria-label="Go to previous month November 2026">prev</button>
  <button aria-label="Go to next month January 2027">next</button>
  <div role="gridcell" aria-label="Block, 13:00 to 18:30, Wednesday, December 2, 2026, Busy, Recurring event">Block</div>
  <div role="gridcell" aria-label="Daily Standup, 9:00 to 9:15, Thursday, December 3, 2026, Busy">Standup</div>
  <div role="gridcell" aria-label="Geburtstag, all day, Friday, December 4, 2026, Free">Geburtstag</div>
  <div role="gridcell" aria-label="Standup, 9:00 to 9:15, Thursday, December 3, 2026, Busy">Dublette</div>
  <div role="gridcell" aria-label="Kein Datum, 10:00 to 11:00">ohne Datum</div>
  <div role="gridcell" aria-label="+3 more events">more</div>
  <div role="gridcell" aria-label="2 weitere Termine">weitere</div>
  <div role="gridcell" aria-label="   ">leer</div>
  <div role="gridcell" aria-label="Mittag, 12:00 to 13:00, Monday, December 7, 2026, Busy">Mittag</div>
  <div role="gridcell" aria-label="Nur Text ohne Zeit, Monday, December 7, 2026">keine Zeit</div>
</body></html>`;

const PICKER_ONLY_FIXTURE = `<!doctype html><html><body>
  <button aria-label="March 2027, select to change the month">picker</button>
</body></html>`;

const NO_HEADER_FIXTURE = `<!doctype html><html><body><p>nichts Datumsartiges hier</p></body></html>`;

describe('readRenderedMonthView (echter DOM)', () => {
  let browser;
  before(async () => { browser = await launchBrowser(); });
  after(async () => { await browser?.close(); });

  test('liest den angezeigten Monat aus dem Jump-Header', async () => {
    const { context, page } = await openFixture(browser, MONTH_FIXTURE);
    try {
      const r = await readRenderedMonthView(page);
      assert.equal(r.source, 'displayed-header');
      assert.equal(r.year, 2026);
      assert.equal(r.month, 12);
      assert.equal(r.startDate, '2026-12-01');
      assert.equal(r.endDate, '2026-12-31');
      assert.equal(r.readError, undefined);
    } finally {
      await context.close();
    }
  });

  test('Picker-Label "…, select to change the month" wird als month-picker gelesen', async () => {
    // Produktfehler (behoben): der isHeader-Regex matchte das Wort "month" im Picker-Label,
    // out.pickers wurde nie befuellt und der Picker-Fallback war tot.
    const { context, page } = await openFixture(browser, PICKER_ONLY_FIXTURE);
    try {
      const r = await readRenderedMonthView(page);
      assert.equal(r.source, 'month-picker');
      assert.equal(r.year, 2027);
      assert.equal(r.month, 3);
      assert.equal(r.readError, undefined);
    } finally {
      await context.close();
    }
  });

  test('Displayed-Header gewinnt gegenueber dem Picker, wenn beide vorhanden sind', async () => {
    const html = `<!doctype html><html><body>
      <h1 aria-label="December 2026, Jump to a specific date or date range.">December 2026</h1>
      <button aria-label="January 2027, select to change the month">picker</button>
    </body></html>`;
    const { context, page } = await openFixture(browser, html);
    try {
      const r = await readRenderedMonthView(page);
      assert.equal(r.source, 'displayed-header');
      assert.equal(r.month, 12);
      assert.equal(r.year, 2026);
    } finally {
      await context.close();
    }
  });

  test('meldet ehrlich "no-displayed-month-header" ohne Monatsangabe', async () => {
    const { context, page } = await openFixture(browser, NO_HEADER_FIXTURE);
    try {
      const r = await readRenderedMonthView(page);
      assert.equal(r.source, null);
      assert.equal(r.startDate, null);
      assert.equal(r.readError, 'no-displayed-month-header');
    } finally {
      await context.close();
    }
  });
});

describe('collectMonthCalendarLabels (echter DOM)', () => {
  let browser;
  before(async () => { browser = await launchBrowser(); });
  after(async () => { await browser?.close(); });

  test('sammelt datierte Termin-Labels, dedupliziert und zaehlt Truncation-Marker', async () => {
    const { context, page } = await openFixture(browser, MONTH_FIXTURE);
    try {
      const r = await collectMonthCalendarLabels(page);
      // Dublette "Standup ..." ist ein anderes Label -> bleibt; exakt identische wuerden dedupliziert.
      assert.ok(r.labels.some((l) => l.startsWith('Block, 13:00')));
      assert.ok(r.labels.some((l) => l.startsWith('Daily Standup')));
      assert.ok(r.labels.some((l) => l.startsWith('Mittag')));
      assert.ok(!r.labels.some((l) => l.startsWith('Kein Datum')), 'Label ohne Datum zaehlt nicht');
      assert.ok(!r.labels.some((l) => l.startsWith('Nur Text')), 'Label ohne Zeit zaehlt nicht');
      assert.ok(r.truncationMarkers.includes('+3 more events'));
      assert.ok(r.truncationMarkers.includes('2 weitere Termine'));
      assert.equal(r.collectError, null);
    } finally {
      await context.close();
    }
  });

  test('respektiert das max-Limit', async () => {
    const { context, page } = await openFixture(browser, MONTH_FIXTURE);
    try {
      const r = await collectMonthCalendarLabels(page, { max: 2 });
      assert.equal(r.labels.length, 2);
    } finally {
      await context.close();
    }
  });
});

describe('clickMonthNavButton / clickMonthOverflowMarker (echte Klicks)', () => {
  let browser;
  before(async () => { browser = await launchBrowser(); });
  after(async () => { await browser?.close(); });

  test('clickMonthNavButton klickt den passenden Button und liefert true', async () => {
    const html = `<!doctype html><html><body>
      <button aria-label="Go to next month January 2027" onclick="window.__next=(window.__next||0)+1">n</button>
      <button aria-label="Go to previous month November 2026" onclick="window.__prev=(window.__prev||0)+1">p</button>
    </body></html>`;
    const { context, page } = await openFixture(browser, html);
    try {
      assert.equal(await clickMonthNavButton(page, 'next'), true);
      assert.equal(await page.evaluate(() => window.__next), 1);
      assert.equal(await page.evaluate(() => window.__prev), undefined);
      assert.equal(await clickMonthNavButton(page, 'previous'), true);
      assert.equal(await page.evaluate(() => window.__prev), 1);
    } finally {
      await context.close();
    }
  });

  test('clickMonthNavButton liefert false, wenn kein Button existiert', async () => {
    const { context, page } = await openFixture(browser, NO_HEADER_FIXTURE);
    try {
      assert.equal(await clickMonthNavButton(page, 'previous'), false);
    } finally {
      await context.close();
    }
  });

  test('clickMonthNavButton: Klick-Exception wird zu false (try/catch-Pfad)', async () => {
    // Button mit ueberschriebenem click, der wirft -> Rueckgabe false.
    const html = `<!doctype html><html><body>
      <button aria-label="Go to next month January 2027" id="b">n</button>
      <script>document.getElementById('b').click = () => { throw new Error('boom'); };</script>
    </body></html>`;
    const { context, page } = await openFixture(browser, html);
    try {
      assert.equal(await clickMonthNavButton(page, 'next'), false);
    } finally {
      await context.close();
    }
  });

  test('clickMonthOverflowMarker klappt den passenden Marker auf (exakter Label-Match)', async () => {
    const html = `<!doctype html><html><body>
      <div aria-label="+2 more events" onclick="window.__m=(window.__m||[]).concat('a')">a</div>
      <div aria-label="3 weitere Termine" onclick="window.__m=(window.__m||[]).concat('b')">b</div>
    </body></html>`;
    const { context, page } = await openFixture(browser, html);
    try {
      assert.equal(await clickMonthOverflowMarker(page, '3 weitere Termine'), true);
      assert.deepEqual(await page.evaluate(() => window.__m), ['b']);
      assert.equal(await clickMonthOverflowMarker(page, 'gibt es nicht'), false);
    } finally {
      await context.close();
    }
  });

  test('clickMonthOverflowMarker ohne Ziel-Label klickt den ersten Marker', async () => {
    const html = `<!doctype html><html><body>
      <div aria-label="+5 more events" onclick="window.__m=1">a</div>
    </body></html>`;
    const { context, page } = await openFixture(browser, html);
    try {
      assert.equal(await clickMonthOverflowMarker(page, ''), true);
      assert.equal(await page.evaluate(() => window.__m), 1);
    } finally {
      await context.close();
    }
  });
});
