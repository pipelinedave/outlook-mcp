import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import {
  normalizeCalendarDate,
  verifyMonthCoverage,
  mapYToClockTime,
  isClockLabelOnly,
  parseWeekNumberFromNav,
  dedupeBusySlots,
  parseJwtIdentity,
  parseGetScheduleResponse,
} from '../src/owa.js';

// Luecken-Schliessung (Coverage 2027-01-01): reine Helfer in owa.js, deren
// Fehler-/Default-Zweige in der Baseline nicht ausgefuehrt waren.

describe('normalizeCalendarDate: Sonderfaelle', () => {
  test('leerer Input -> undefined', () => {
    assert.equal(normalizeCalendarDate(''), undefined);
    assert.equal(normalizeCalendarDate(null), undefined);
  });

  test('zeitzonenlos mit Sekunden-Default und ohne Sekunden', () => {
    assert.equal(normalizeCalendarDate('2027-01-05T08:30'), '2027-01-05T08:30:00');
    assert.equal(normalizeCalendarDate('2027-01-05T08:30:15'), '2027-01-05T08:30:15');
  });

  test('zeitzonenlos ohne ISO-Muster -> unveraendert', () => {
    assert.equal(normalizeCalendarDate('morgen frueh'), 'morgen frueh');
  });

  test('Offset-Angabe wird eindeutig als UTC-ISO normalisiert', () => {
    assert.equal(normalizeCalendarDate('2027-01-05T08:30:00+01:00'), '2027-01-05T07:30:00.000Z');
  });

  test('ungueltiger Datum-mit-Offset -> Input unveraendert zurueck', () => {
    assert.equal(normalizeCalendarDate('2027-13-45T99:99:99Z'), '2027-13-45T99:99:99Z');
  });
});

describe('verifyMonthCoverage: ungueltige Range', () => {
  test('fehlerhaftes Datumsformat -> rangeVerified false', () => {
    const r = verifyMonthCoverage({ startDate: '2027/01/01', endDate: '2027-01-31', renderedMonths: [] });
    assert.equal(r.rangeVerified, false);
    assert.equal(r.totalDays, 0);
  });

  test('start nach end -> rangeVerified false', () => {
    const r = verifyMonthCoverage({ startDate: '2027-02-10', endDate: '2027-02-01' });
    assert.equal(r.rangeVerified, false);
  });

  test('ohne Argumente -> defensiver Default', () => {
    assert.equal(verifyMonthCoverage().rangeVerified, false);
  });
});

describe('mapYToClockTime: Fallback-Pfade', () => {
  const ruler = [
    { time: '08:00', top: 0 },
    { time: '09:00', top: 60 },
  ];

  test('keine gueltigen Eintraege -> null', () => {
    assert.equal(mapYToClockTime(ruler, 'abc'), null);
    assert.equal(mapYToClockTime([], 10), null);
    assert.equal(mapYToClockTime(null, 10), null);
  });

  test('Chip unterhalb der letzten Rasterlinie ohne Stundenhoehe -> null', () => {
    // Nur EIN Rasterpunkt: kein Schritt-Ableiten moeglich, estimateHourPx liefert 0.
    const single = [{ time: '08:00', top: 0 }];
    assert.equal(mapYToClockTime(single, 500), null);
  });

  test('Chip deutlich unter Rasterlinie mit expliziter hourPx -> Zeit fortgeschrieben', () => {
    // best = 09:00 bei top 60, y = 60 + 2 Stunden * 60px
    assert.equal(mapYToClockTime(ruler, 180, { hourPx: 60 }), '11:00');
  });

  test('Chip unterhalb aller Rasterpunkte -> ab letztem Raster fortgeschrieben', () => {
    const above = [{ time: '08:00', top: 0 }, { time: '09:00', top: 60 }];
    // best = 09:00 (top 60); y=240 liegt 180px darunter = 3 Stunden bei 60px/h -> 12:00
    assert.equal(mapYToClockTime(above, 240, { hourPx: 60 }), '12:00');
  });
});

describe('isClockLabelOnly + parseWeekNumberFromNav', () => {
  test('isClockLabelOnly: leer/falsy -> false, Uhrzeiten -> true', () => {
    assert.equal(isClockLabelOnly(''), false);
    assert.equal(isClockLabelOnly(null), false);
    assert.equal(isClockLabelOnly('9 am'), true);
    assert.equal(isClockLabelOnly('  10:30  '), true);
    assert.equal(isClockLabelOnly('Meeting 10:30'), false);
  });

  test('parseWeekNumberFromNav: leer, kein Muster, Bereich ausserhalb 1..53', () => {
    assert.equal(parseWeekNumberFromNav(''), null);
    assert.equal(parseWeekNumberFromNav('Kalender'), null);
    assert.equal(parseWeekNumberFromNav('(Week 0)'), null);
    assert.equal(parseWeekNumberFromNav('(KW 54)'), null);
    assert.equal(parseWeekNumberFromNav('(KW 7)'), 7);
  });
});

describe('dedupeBusySlots: Ersetzungs-Regeln', () => {
  test('leere/ungueltige Slots werden verworfen', () => {
    assert.deepEqual(dedupeBusySlots(null), []);
    assert.deepEqual(dedupeBusySlots([null, { start: '09:00' }]), []);
  });

  test('Pseudo-Slot wird durch echten Titel ersetzt', () => {
    const r = dedupeBusySlots([
      { date: '2027-01-05', start: '09:00', end: '10:00', title: 'Homeoffice' },
      { date: '2027-01-05', start: '09:00', end: '10:00', title: 'Planung' },
    ]);
    assert.equal(r.length, 1);
    assert.equal(r[0].title, 'Planung');
  });

  test('gleicher Zeitslot, beide echt: laengerer Titel gewinnt', () => {
    const r = dedupeBusySlots([
      { date: '2027-01-05', start: '09:00', end: '10:00', title: 'Kurz' },
      { date: '2027-01-05', start: '09:00', end: '10:00', title: 'Sehr langer Titel' },
    ]);
    assert.equal(r[0].title, 'Sehr langer Titel');
  });

  test('Ganztag wird pro Tag zusammengefasst', () => {
    const r = dedupeBusySlots([
      { date: '2027-01-05', allDay: true, title: 'Urlaub' },
      { date: '2027-01-05', allDay: true, title: 'Urlaub (ganztaegig)' },
    ]);
    assert.equal(r.length, 1);
  });
});

describe('parseJwtIdentity: defekte Tokens', () => {
  test('leer / ein Segment -> leeres Objekt', () => {
    assert.deepEqual(parseJwtIdentity(''), {});
    assert.deepEqual(parseJwtIdentity('nur-ein-segment'), {});
  });

  test('ungueltiges Base64-JSON -> leeres Objekt', () => {
    assert.deepEqual(parseJwtIdentity('aaa.%%%notjson.ccc'), {});
  });

  test('Claims ohne @ bzw. falscher Typ werden nicht uebernommen', () => {
    const payload = Buffer.from(JSON.stringify({ upn: 'kein-mail', unique_name: 'a@b.de', name: 42 })).toString('base64url');
    const r = parseJwtIdentity(`h.${payload}.s`);
    assert.equal(r.upn, null);
    assert.equal(r.uniqueName, 'a@b.de');
    assert.equal(r.name, null);
  });
});

describe('parseGetScheduleResponse: Fehlerklassen', () => {
  test('Nicht-JSON -> kind non-json', () => {
    const r = parseGetScheduleResponse('<html>');
    assert.equal(r.ok, false);
    assert.equal(r.errorInfo.kind, 'non-json');
  });

  test('leerer Envelope (null) -> empty-envelope', () => {
    const r = parseGetScheduleResponse('null');
    assert.equal(r.errorInfo.kind, 'empty-envelope');
  });

  test('GraphQL-Errors -> graphql-errors mit max. 5 Eintraegen', () => {
    const errors = Array.from({ length: 7 }, (_, i) => ({ message: `e${i}` }));
    const r = parseGetScheduleResponse(JSON.stringify({ errors }));
    assert.equal(r.errorInfo.kind, 'graphql-errors');
    assert.equal(r.errorInfo.errors.length, 5);
  });

  test('fehlende schedules -> missing-schedules', () => {
    const r = parseGetScheduleResponse(JSON.stringify([{ data: {} }]));
    assert.equal(r.errorInfo.kind, 'missing-schedules');
  });

  test('gueltiges Array-Wrapper-Envelope -> ok', () => {
    const r = parseGetScheduleResponse(JSON.stringify([{ data: { getSchedule: { schedules: [{ a: 1 }] } } }]));
    assert.equal(r.ok, true);
    assert.equal(r.schedules.length, 1);
  });
});
