import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { parseMonthHeaderText } from '../src/owa.js';

// Branch-Abdeckung (Coverage 2027-01-01) fuer parseMonthHeaderText: jede
// Ablehnungs- und Erkennungsregel bekommt einen konkreten Eingabefall.
// Reine Funktion, keine Mocks.

const ok = (text, year, month) => {
  const r = parseMonthHeaderText(text);
  assert.ok(r, `erwartet Treffer fuer "${text}"`);
  assert.equal(r.year, year, `Jahr fuer "${text}"`);
  assert.equal(r.month, month, `Monat fuer "${text}"`);
  return r;
};
const rejects = (text) => assert.equal(parseMonthHeaderText(text), null, `erwartet null fuer "${text}"`);

describe('parseMonthHeaderText: Eingabe-Guards', () => {
  test('leer / undefined / nur Whitespace -> null', () => {
    rejects('');
    rejects(undefined);
    rejects('   \n\t ');
  });
});

describe('parseMonthHeaderText: Ablehnungs-Regeln', () => {
  test('Day-Picker-Label "25, January, 2027" -> null (konkretes Datum, kein Monat)', () => {
    rejects('25, January, 2027');
    rejects('3, März, 2027');
  });

  test('Ereignis-Zaehler "3 events"/"2 Termine" -> null', () => {
    rejects('3 events December 2026');
    rejects('2 Termine Dezember 2026');
  });

  test('Navigations-Labels "Go to" / "next month" / "previous month" -> null', () => {
    rejects('Go to December 2026');
    rejects('Go to today');
    rejects('Next month December 2026');
    rejects('previous month November 2026');
  });

  test('"selected date"/"today date" -> null', () => {
    rejects('selected date December 2026');
    rejects("today's date December 2026");
    rejects('today date December 2026');
  });

  test('deutsche Navigations-Formulierung "zum/gehe zu … Monat" -> null', () => {
    rejects('Zum nächsten Monat Dezember 2026');
    rejects('Gehe zu Dezember Monat 2026');
    rejects('vorherige Monat 2026');
  });

  test('"ausgewähltes/heutiges Datum" -> null', () => {
    rejects('ausgewähltes Datum Dezember 2026');
    rejects('heutiges Datum 2026');
  });

  test('Kalender-Event-Label (Zeitfenster) -> null', () => {
    rejects('TeamSync, 10:00 to 11:00, Monday, December 7, 2026, Busy');
  });

  test('numerisches Datum "12/2026" (ohne Jahres-Fuehrung) -> null', () => {
    rejects('12/2026');
    rejects('1-2027');
  });

  test('Monatsname ohne Jahr -> null', () => {
    rejects('Dezember');
  });

  test('Jahr ausserhalb 1970..2200 -> null', () => {
    rejects('December 1969');
    rejects('December 2201');
  });

  test('ungueltiger Monatsname (kein Eintrag in MONTH_NAMES) -> null', () => {
    rejects('Fooary 2026');
  });
});

describe('parseMonthHeaderText: Erkennung', () => {
  test('EN "December 2026, Jump to ..." -> Monat 12', () => {
    const r = ok('December 2026, Jump to a specific date or date range.', 2026, 12);
    assert.equal(r.startDate, '2026-12-01');
    assert.equal(r.endDate, '2026-12-31');
  });

  test('Jahr zuerst "2026 December, …" -> Monat 12 (yearFirst-Zweig)', () => {
    ok('2026 December, Jump to a specific date or date range.', 2026, 12);
  });

  test('numerisch ISO "2026-03" -> Monat 3 (numeric-Zweig, Jahr zuerst)', () => {
    ok('2026-03', 2026, 3);
  });

  test('mehrdeutiges "03.2026" (Monat/Jahr ohne Namen) wird bewusst verworfen', () => {
    // Bestehende Regel (Zeile ~738): MM/YYYY ohne Monatsname ist nicht eindeutig.
    rejects('03.2026');
  });

  test('numerisch "2026.03" (Jahr zuerst, Punkt) -> Monat 3 (numeric-Zweig)', () => {
    ok('2026.03', 2026, 3);
  });

  test('Monat mit Komma-Suffix "März 2027, select to change the month" -> Monat 3', () => {
    ok('März 2027, select to change the month', 2027, 3);
  });

  test('Text wird auf 200 Zeichen gekuerzt', () => {
    const long = 'December 2026, ' + 'x'.repeat(300);
    const r = parseMonthHeaderText(long);
    assert.ok(r);
    assert.equal(r.text.length, 200);
  });

  test('ohne Monat und ohne numerisches Muster -> null', () => {
    rejects('nichts datumsartiges hier');
  });
});
