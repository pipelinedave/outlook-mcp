import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { buildGeometryEventLabel, deriveEventLabelFromNode, mapYToClockTime } from '../src/owa.js';

describe('geometry-derived calendar labels', () => {
  test('invalid and valid dates through the geometry label builder', () => {
    assert.equal(buildGeometryEventLabel({ title: 'Planung', start: '09:00', dateIso: 'bad' }), null);
    assert.equal(buildGeometryEventLabel({ title: 'Planung', start: '09:00', dateIso: '2027-13-01' }), null);
    assert.equal(buildGeometryEventLabel({ title: 'Planung', start: '09:00', dateIso: '2027-01-32' }), null);
    assert.equal(buildGeometryEventLabel({ title: 'Planung', start: '09:00', dateIso: '2027-01-05' }), 'Planung, 09:00, Tuesday, January 5, 2027');
  });

  test('requires title, date and start time; formats all-day and timed events', () => {
    const dateIso = '2027-01-05';
    assert.equal(buildGeometryEventLabel({ title: '   ', start: '09:00', dateIso }), null);
    assert.equal(buildGeometryEventLabel({ title: 'Planung', start: '09:00', dateIso: 'bad' }), null);
    assert.equal(buildGeometryEventLabel({ title: 'Urlaub', dateIso, allDay: true }), 'Urlaub, all day event, Tuesday, January 5, 2027');
    assert.equal(buildGeometryEventLabel({ title: 'Planung', start: '09:00', dateIso }), 'Planung, 09:00, Tuesday, January 5, 2027');
    assert.equal(buildGeometryEventLabel({ title: 'Planung', start: '09:00', end: '10:00', dateIso }), 'Planung, 09:00 to 10:00, Tuesday, January 5, 2027');
  });

  test('rejects no-area, blockers and labels without sufficient geometry', () => {
    assert.equal(deriveEventLabelFromNode({ text: 'Planung', rect: { width: 0, height: 20 } }).reason, 'no-area');
    assert.equal(deriveEventLabelFromNode({ text: 'Working elsewhere', area: true }).reason, 'work-location');
    assert.equal(deriveEventLabelFromNode({ ariaLabel: '9:00 AM to 10:00 AM', rect: { width: 40, height: 20 } }).reason, 'no-date');
    assert.equal(deriveEventLabelFromNode({ text: 'Urlaub, all day', rect: { width: 40, height: 20 } }).reason, 'no-date');
    assert.equal(deriveEventLabelFromNode({ text: 'Meeting', rect: { width: 40, height: 20 } }).reason, 'no-time-source');
    assert.equal(deriveEventLabelFromNode({ text: 'Meeting', inGrid: true, rect: { width: 40, height: 20 } }).reason, 'no-time-source');
  });

  test('mapYToClockTime rejects malformed points and handles the out-of-ruler boundary', () => {
    assert.equal(mapYToClockTime([null, { time: 'no time', top: 0 }], 100), null);
    assert.equal(mapYToClockTime([{ time: '08:00', top: 0 }, { time: '09:00', top: 60 }], 180, { hourPx: 60 }), '11:00');
    assert.equal(mapYToClockTime([{ time: '08:00', top: 0 }, { time: '09:00', top: 60 }], 2000, { hourPx: 60 }), null);
  });
});
