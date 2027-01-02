import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, resolve } from 'node:path';
import {
  buildCalendarWeekDateUrl,
  buildCalendarMonthUrl,
  parseMonthHeaderText,
  renderedWeekContainsRange,
  waitForMessageList,
  extractDraftFieldsFromText,
  parseWeekHeaderText,
  normalizeMonthLabel
} from '../src/owa.js';

describe('Direkte Kalender-Datumsnavigation', () => {
  test('Datumspfad bildet Woche und Monat mit Realm korrekt', () => {
    assert.equal(buildCalendarWeekDateUrl('adesso.de', '2027-01-11'),
      'https://outlook.office.com/calendar/view/week/2027/1/11?realm=adesso.de');
    assert.equal(buildCalendarMonthUrl('d-velop.de', '2027-01-11'),
      'https://outlook.office.com/calendar/view/month/2027/1/11?realm=d-velop.de');
    assert.equal(buildCalendarMonthUrl(null), 'https://outlook.office.com/calendar/view/month');
    assert.throws(() => buildCalendarWeekDateUrl(null, '2027-13-99'), /Ungültiges Kalenderdatum/);
  });

  test('Wochenkopf verifiziert alle Tage der Anfrage, nicht nur Starttag', () => {
    const december = { startDate: '2026-12-28', endDate: '2027-01-03' };
    assert.equal(renderedWeekContainsRange(december, '2027-01-01', '2027-01-03'), true);
    assert.equal(renderedWeekContainsRange(december, '2027-01-04', '2027-01-08'), false);
  });

  test('Wochenkopf über Jahreswechsel nimmt Endjahr aus Datum, nicht aus letztem Kalendermonat', () => {
    assert.deepEqual(parseWeekHeaderText('2026, December 28 – 2027, January 03, Jump to a specific date or date range.'), {
      startDate: '2026-12-28', endDate: '2027-01-03'
    });
  });
});

describe('Realm- und Locale-robuster Monatskopf', () => {
  test('EN, DE, numerische Kalenderheader werden geparst', () => {
    assert.equal(parseMonthHeaderText('January 2027, Jump to a specific date or date range.').month, 1);
    assert.equal(parseMonthHeaderText('Januar 2027, Zum Ändern des Monats auswählen').month, 1);
    assert.equal(parseMonthHeaderText('janvier 2027, sauter à une date').month, 1);
    assert.equal(parseMonthHeaderText('January 2027\n12 events'), null);
    assert.deepEqual(((parsed) => ({ year: parsed.year, month: parsed.month }))(parseMonthHeaderText('2027 January, select to change the month')), { year: 2027, month: 1 });
    assert.deepEqual(((parsed) => ({ year: parsed.year, month: parsed.month }))(parseMonthHeaderText('2026 December, Jump to a specific date or date range.')), { year: 2026, month: 12 });
    assert.equal(normalizeMonthLabel('2026 December, select to change the month'), 'December 2026, select to change the month');
    assert.equal(normalizeMonthLabel('January 2027, select to change the month'), 'January 2027, select to change the month');
    assert.equal(parseMonthHeaderText('25, January, 2027'), null, 'Picker-Datum ist kein Monatsheader');
    assert.deepEqual(
      (({ year, month }) => ({ year, month }))(parseMonthHeaderText('2027-01')),
      { year: 2027, month: 1 }
    );
    assert.equal(parseMonthHeaderText('Go to next month January 2027'), null);
    assert.equal(parseMonthHeaderText('Meeting, 10:00 to 11:00, January 12, 2027'), null);
  });
});

describe('Nachrichtenliste und Entwurfs-Readback', () => {
  test('Entwürfe werden auch aus einem Konversations-Stack ausgewählt, nicht nur im drafts-Ordner', () => {
    const source = readFileSync(resolve(dirname(fileURLToPath(import.meta.url)), '../src/owa.js'), 'utf8');
    assert.match(source, /if \(targetEntry\.c\.isDraft\) \{/);
    assert.doesNotMatch(source, /if \(targetEntry\.c\.isDraft && preferDraft\) \{/);
  });

  test('Message-list-Timeouts werden begrenzt nachgepollt', async () => {
    let visible = false;
    let attempts = 0;
    const page = {
      async waitForSelector(_selector, { timeout } = {}) {
        attempts++;
        if (!visible) {
          await new Promise((resolve) => setTimeout(resolve, Math.min(2, timeout || 2)));
          throw new Error('waiting for message list');
        }
      },
      locator() { return { async count() { return visible ? 1 : 0; } }; },
      async waitForTimeout() { visible = true; }
    };
    const result = await waitForMessageList(page, { timeoutMs: 1000, retries: 2, pollMs: 1 });
    assert.deepEqual(result, { ready: true, attempts: 2, count: 1 });
    assert.equal(attempts, 2);
  });

  test('stabile leere Liste wirft klaren Timeout statt 60s-Poll-Schleife', async () => {
    const page = {
      async waitForSelector() { await new Promise((resolve) => setTimeout(resolve, 1)); },
      locator() { return { async count() { return 0; } }; },
      async waitForTimeout() {}
    };
    await assert.rejects(
      () => waitForMessageList(page, { timeoutMs: 5, retries: 0 }),
      /Nachrichtenliste .* nicht geladen/
    );
  });

  test('Erst-Read ueberzieht das Deadline-Fenster -> Schleife bricht ehrlich ab (remaining <= 0)', async () => {
    // attempt 0 verbraucht mehr Zeit als timeoutMs: die naechste Iteration
    // darf NICHT nochmal pollern — remaining <= 0 bricht die Schleife.
    const page = {
      async waitForSelector() {
        await new Promise((resolve) => setTimeout(resolve, 15));
        throw new Error('slow first read');
      },
      locator() { return { async count() { return 0; } }; },
      async waitForTimeout() {}
    };
    await assert.rejects(
      () => waitForMessageList(page, { timeoutMs: 10, retries: 2, pollMs: 1 }),
      (err) => /Nachrichtenliste .* nicht geladen/.test(err.message) && /slow first read/.test(err.message)
    );
  });

  test('Zahlenfehler (count() rejection) wird als fehlender Beleg gewertet, nicht als Crash', async () => {
    // Der .catch(() => null) Pfad: locator().count() wirft -> count null ->
    // typeof count !== 'number' -> Readiness ohne Zahlenbeleg, aber ready.
    const page = {
      async waitForSelector() {},
      locator() { return { count() { return Promise.reject(new Error('execution context destroyed')); } }; },
      async waitForTimeout() {}
    };
    const result = await waitForMessageList(page, { timeoutMs: 1000, retries: 2, pollMs: 1 });
    assert.deepEqual(result, { ready: true, attempts: 1, count: null });
  });

  test('Draft-Header werden getrennt von Body/Signatur extrahiert', () => {
    const result = extractDraftFieldsFromText(
      'An: to@example.test\nCc: cc@example.test\nBetreff: Entwurf\n\nHallo!\n\n--\nSignatur'
    );
    assert.deepEqual(result.rawHeaders, [
      'An: to@example.test', 'Cc: cc@example.test', 'Betreff: Entwurf'
    ]);
    assert.equal(result.body, 'Hallo!\n\n--\nSignatur');
    assert.equal(extractDraftFieldsFromText('-- Signatur').headersFound, false);
  });
});
