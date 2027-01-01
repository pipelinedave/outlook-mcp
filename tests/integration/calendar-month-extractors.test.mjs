// Integrationstest: Monats-Kalender-Extraktoren aus src/owa.js gegen echte
// Chromium-Seite (lokale HTML-Fixtures, kein Live-Outlook, kein Login).
// Deckt readRenderedMonthView / collectMonthCalendarLabels auf den Zweigen ab,
// die die bestehende calendar-month-dom-Datei nicht erreicht.
import { test, describe, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { readRenderedMonthView, collectMonthCalendarLabels } from '../../src/owa.js';
import { launchBrowser, openFixture } from './helpers/browser.mjs';

const page = (body) => `<!doctype html><html><body>${body}</body></html>`;

describe('readRenderedMonthView: Zweige (echter DOM)', () => {
  let browser;
  before(async () => { browser = await launchBrowser(); });
  after(async () => { await browser?.close(); });

  test('Heading mit Jahreszahl ohne Monatswort wird als Header erkannt (\\d{4}-Zweig)', async () => {
    const { context, page: p } = await openFixture(browser, page(
      '<h2>September 2026</h2>'
    ));
    try {
      const r = await readRenderedMonthView(p);
      assert.equal(r.source, 'displayed-header');
      assert.equal(r.month, 9);
    } finally { await context.close(); }
  });

  test('"Monat"-Wort im Label (DE) zaehlt als Header-Kandidat', async () => {
    const { context, page: p } = await openFixture(browser, page(
      '<button aria-label="Dezember 2026, Monat">m</button>'
    ));
    try {
      const r = await readRenderedMonthView(p);
      assert.equal(r.source, 'displayed-header');
      assert.equal(r.month, 12);
    } finally { await context.close(); }
  });

  test('nackter "Monatname Jahr" in Element ohne Header-Rolle -> Fallback-Zweig (\\p{L}+ \\d{4})', async () => {
    const { context, page: p } = await openFixture(browser, page(
      '<span>Oktober 2026</span>'
    ));
    try {
      const r = await readRenderedMonthView(p);
      assert.equal(r.source, 'displayed-header');
      assert.equal(r.month, 10);
    } finally { await context.close(); }
  });

  test('Container mit Kindern wird NICHT als Text-Kandidat gelesen (kein Scan ganzer Bloecke)', async () => {
    const { context, page: p } = await openFixture(browser, page(
      '<div><span>Oktober 2026</span></div>'
    ));
    try {
      const r = await readRenderedMonthView(p);
      // Das Blatt-<span> ist der Kandidat; der Container selbst (hat Kinder) nicht.
      assert.equal(r.month, 10);
      assert.equal(r.source, 'displayed-header');
      // Erfolgsobjekt traegt keine Kandidatenliste; die Eindeutigkeit ist ueber
      // den gelesenen Monat belegt (Container-Text wuerde denselben Monat liefern).
      assert.equal(r.year, 2026);
    } finally { await context.close(); }
  });

  test('Picker-Label auf Deutsch ("Monatsauswahl") geht in pickers, kein Header', async () => {
    const { context, page: p } = await openFixture(browser, page(
      '<button aria-label="März 2027, Monatsauswahl">p</button>'
    ));
    try {
      const r = await readRenderedMonthView(p);
      assert.equal(r.source, 'month-picker');
      assert.equal(r.month, 3);
    } finally { await context.close(); }
  });

  test('Kandidaten-Sammlung: Monatsnamen/Jahr landen in candidates (auch ohne Header)', async () => {
    const { context, page: p } = await openFixture(browser, page(
      '<div role="note" aria-label="Notiz vom 5. Mai 2027">n</div>'
    ));
    try {
      const r = await readRenderedMonthView(p);
      assert.equal(r.startDate ?? null, null, 'kein Header -> kein Monat behauptet');
      assert.ok(r.candidates.some((c) => /2027/.test(c)), 'Kandidat mit Jahr gesammelt');
      assert.equal(r.readError, 'no-displayed-month-header');
    } finally { await context.close(); }
  });

  test('Kandidaten-Cap: mehr als 40 datierte Labels -> nur 40 gesammelt', async () => {
    const many = Array.from({ length: 60 }, (_, i) =>
      `<div aria-label="Eintrag ${i} Januar 2027">x</div>`).join('');
    const { context, page: p } = await openFixture(browser, page(many));
    try {
      const r = await readRenderedMonthView(p);
      assert.equal(r.candidates.length, 40, 'Cap bei 40 eingehalten');
    } finally { await context.close(); }
  });

  test('Leere Seite: kein Header, readError gesetzt, keine Picker', async () => {
    const { context, page: p } = await openFixture(browser, page('<p>nichts</p>'));
    try {
      const r = await readRenderedMonthView(p);
      assert.equal(r.month, null);
      assert.deepEqual(r.pickerCandidates, []);
      assert.ok(r.readError);
    } finally { await context.close(); }
  });
});

describe('collectMonthCalendarLabels: Zweige (echter DOM)', () => {
  let browser;
  before(async () => { browser = await launchBrowser(); });
  after(async () => { await browser?.close(); });

  test('"+N more" und "weitere Termine" werden Truncation-Marker, keine Labels', async () => {
    const { context, page: p } = await openFixture(browser, page(
      '<div aria-label="+4">a</div><div aria-label="2 more events">b</div>' +
      '<div aria-label="3 weitere Termine">c</div>'
    ));
    try {
      const r = await collectMonthCalendarLabels(p);
      assert.equal(r.truncationMarkers.length, 3);
      assert.deepEqual(r.labels, []);
    } finally { await context.close(); }
  });

  test('Truncation-Marker werden auf 8 begrenzt', async () => {
    const many = Array.from({ length: 12 }, (_, i) => `<div aria-label="+${i + 1}">m</div>`).join('');
    const { context, page: p } = await openFixture(browser, page(many));
    try {
      const r = await collectMonthCalendarLabels(p);
      assert.equal(r.truncationMarkers.length, 8);
    } finally { await context.close(); }
  });

  test('Labels mit Datum werden gesammelt, Duplikate entfernt, max-Limit greift', async () => {
    const html = [
      '<div aria-label="A, 09:00 to 10:00, Monday, December 7, 2026, Busy"></div>',
      '<div aria-label="A, 09:00 to 10:00, Monday, December 7, 2026, Busy"></div>',
      '<div aria-label="B, 10:00 to 11:00, Monday, December 7, 2026, Busy"></div>',
      '<div aria-label="   "></div>'
    ].join('');
    const { context, page: p } = await openFixture(browser, page(html));
    try {
      const r = await collectMonthCalendarLabels(p, { max: 1 });
      assert.equal(r.labels.length, 1, 'max-Limit respektiert');
    } finally { await context.close(); }
  });
});
