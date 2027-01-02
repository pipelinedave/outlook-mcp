// Cluster B16 (2027-01-02): Blankett-Zweige exportierter Pure-Helper aus
// gaps-9 (node-nativ, flipbar). Jede Testgruppe zielt auf konkrete
// nicht-genommene Zweige (lcov BRDA Count 0). Keine Dummy-Tests, echte
// Verhaltens-Assertions. Unerreichbare Zweige (defensive catches, tote
// Pruefungen) sind bewusst NICHT hier — siehe Endbericht.
import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import {
  evidenceMatchesExpected,
  extractRecipientWells,
  buildCalendarComposeUrl,
  buildCalendarWeekDateUrl,
  buildCalendarMonthUrl,
  shouldFallbackToMonth,
  verifyMonthCoverage,
  countLabelsInRange,
  weekViewState,
  affordableClicks,
  assembleFreeBusyDiagnostics,
  partitionSlotsByRange,
  decodeAvailabilityView,
  buildGeometryEventLabel,
  parseMailRowTimestamp,
  resolveMailboxVerification,
  zonedTimeToUtcIso,
  formatUtcIsoInZone,
  isCalendarEventLabel,
  parseGetScheduleResponse,
  WEEK_VIEW_STATES
} from '../src/owa.js';

describe('Pure-Helper Blankett-Zweige (Cluster B16)', () => {
  test('evidenceMatchesExpected: leerer Expected -> false; Domain-Treffer -> true', () => {
    // 269: !exp (expected normalisiert zu leer) -> false.
    assert.equal(evidenceMatchesExpected('irgendein Belegtext', ''), false, 'leerer Expected ist nie erfuellt');
    assert.equal(evidenceMatchesExpected('irgendein Belegtext', '   '), false, 'whitespace-only Expected -> false');
    // 278: exp enthaelt @, Local-Part zu kurz (<3), Domain Treffer -> true.
    assert.equal(evidenceMatchesExpected('Bitte an domain.com schreiben', 'xy@domain.com'), true, 'Domain-Match zaehlt');
    // 277 (local-Match) + 278 beide Seiten: lokaler Teil >=3 trifft.
    assert.equal(evidenceMatchesExpected('Spieker, Leonie', 'spieker@x.de'), true, 'Local-Part-Match zaehlt');
    // 278 links-falsch: Domain < 4 Zeichen -> Kurzschluss, kein Treffer.
    assert.equal(evidenceMatchesExpected('irgendein text', 'x@a.b'), false, 'Domain zu kurz -> false');
    // 278 links-wahr, rechts-falsch: Domain lang genug aber nicht im Beleg.
    assert.equal(evidenceMatchesExpected('voellig anderer text', 'xy@beispiel.de'), false, 'Domain nicht im Beleg -> false');
  });

  test('extractRecipientWells: Nicht-Array -> leer; Eintrag ohne Label -> uebersprungen', () => {
    // 506: Array.isArray(entries) falsch -> [] (kein Crash).
    assert.deepEqual(extractRecipientWells(null), { to: [], cc: [] }, 'null -> leere Wells');
    assert.deepEqual(extractRecipientWells('nope'), { to: [], cc: [] }, 'String -> leere Wells');
    // 508: entry ohne label -> String(undefined||'') -> uebersprungen (509).
    assert.deepEqual(
      extractRecipientWells([{ well: 'to' }, { well: 'cc', label: '  ' }]),
      { to: [], cc: [] },
      'Eintraege ohne/leeres Label werden verworfen'
    );
    // Sanity: gueltige Wells werden gezogen.
    assert.deepEqual(
      extractRecipientWells([{ well: 'to', label: 'a@b.de' }, { well: 'von', label: 'v@b.de' }]),
      { to: ['a@b.de'], cc: [] },
      'nur to/cc Wells, von verworfen'
    );
  });

  test('buildCalendarComposeUrl: ohne realm und ohne subject -> keine realm/subject-Teile', () => {
    // 578 (subject || '' rechts) + 580 (realm ? ... : '' false-Seite).
    const url = buildCalendarComposeUrl(null, {});
    assert.ok(!url.includes('realm='), 'realm-less -> kein realm-Param');
    assert.match(url, /subject=$/, 'leerer Subject-Param am Ende (kein follow-Param)');
    // Sanity: mit realm + subject.
    const url2 = buildCalendarComposeUrl('d-velop.de', { subject: 'Termin', body: 'Info' });
    assert.match(url2, /realm=d-velop\.de&/, 'realm-Param vorhanden');
    assert.match(url2, /body=Info/, 'body-Param vorhanden');
  });

  test('buildCalendarWeekDateUrl: ohne iso -> Throw; ohne realm -> kein realm-Param', () => {
    // 614 (iso || '' rechts) -> date='' -> Match fehlt -> Throw.
    assert.throws(() => buildCalendarWeekDateUrl('r.de', null), /Ungültiges Kalenderdatum/);
    // 618 (realm ? ... : '' false-Seite).
    const url = buildCalendarWeekDateUrl(null, '2026-10-19');
    assert.ok(!url.includes('realm'), 'realm-less WeekDate-URL');
    assert.match(url, /\/2026\/10\/19$/, 'Pfadtail datumskonform');
    // Sanity: mit realm.
    assert.match(buildCalendarWeekDateUrl('r.de', '2026-10-19'), /\?realm=r\.de$/, 'realm-Param angehaengt');
  });

  test('buildCalendarMonthUrl: ungültiges iso -> Throw', () => {
    // 634 (Throw-Zweig bei ungültigem Datum).
    assert.throws(() => buildCalendarMonthUrl('r.de', 'kein-datum'), /Ungültiges Kalenderdatum/);
    assert.throws(() => buildCalendarMonthUrl('r.de', '2026-13-01'), /Ungültiges Kalenderdatum/, 'Monat 13 ungültig');
    // Sanity: gueltig.
    assert.match(buildCalendarMonthUrl('r.de', '2026-10-19'), /\/month\/2026\/10\/19\?realm=r\.de$/);
  });

  test('shouldFallbackToMonth: view-Default und error-Leerfall', () => {
    // 854 (view || 'auto' rechts): view=null -> 'auto' -> inklusive true.
    assert.equal(shouldFallbackToMonth({ view: null, error: 'shows not the requested week' }), true, 'null-view faellt auf auto zurueck');
    // 855 (error || '' rechts) + Regex false: kein error -> false.
    assert.equal(shouldFallbackToMonth({ view: 'week' }), false, 'ohne error keine Fallback');
    assert.equal(shouldFallbackToMonth({ view: 'week', error: 'daumenhort' }), false, 'fremder error -> kein Fallback');
    // Sanity: month-view nie Fallback.
    assert.equal(shouldFallbackToMonth({ view: 'month', error: 'shows not the requested week' }), false, 'month-view -> false');
  });

  test('verifyMonthCoverage: renderedMonths=null -> []Fallback, alle Tage ungedeckt', () => {
    // 782 (renderedMonths || [] rechts): null -> leere Liste -> 0 gedeckt.
    const res = verifyMonthCoverage({ startDate: '2026-10-01', endDate: '2026-10-31', renderedMonths: null });
    assert.equal(res.totalDays, 31, 'Oktober hat 31 Tage');
    assert.equal(res.coveredDays, 0, 'ohne gerenderte Monate ist nichts gedeckt');
    assert.equal(res.rangeVerified, false);
    // Sanity: gedeckter Monat -> verified.
    const res2 = verifyMonthCoverage({ startDate: '2026-10-01', endDate: '2026-10-31', renderedMonths: [{ startDate: '2026-10-01', endDate: '2026-10-31' }] });
    assert.equal(res2.rangeVerified, true, 'vollständig gerendert -> verified');
  });

  test('countLabelsInRange: null-Labels -> []Fallback; unparsebares Label -> undated', () => {
    // 3280 (labels || [] rechts): null -> kein Crash, unmeasured.
    const r0 = countLabelsInRange(null, {});
    assert.equal(r0.unmeasured, true, 'ohne Range ungemessen');
    assert.equal(r0.undated, 0);
    // 3282 (!slot -> undated++, continue): 'krach' hat kein Zeitmuster.
    // BEFUND: Im messbaren Pfad wird der Schleifenzähler `undated` verworfen —
    // die Return-Abschaetzung rechnet undated = parsed.length - kept - outOfRange
    // neu (Zeile 3292). Der Zaehlor ist nur im unmeasured-Pfad sichtbar.
    const r1u = countLabelsInRange(['krach ohne zeit'], {});
    assert.equal(r1u.undated, 1, 'unparsebares Label -> undated (unmeasured-Pfad)');
    assert.equal(r1u.unmeasured, true);
    const r1 = countLabelsInRange(['krach ohne zeit'], {
      rangeStartMs: Date.parse('2026-10-19T00:00:00Z'),
      rangeEndMs: Date.parse('2026-10-26T00:00:00Z')
    });
    assert.equal(r1.inRange, 0, 'unparsebares Label zaehlt nicht als inRange');
    assert.equal(r1.unmeasured, false);
    // 3282 false-Seite (parsed.push): parsebares Label im Range.
    const r2 = countLabelsInRange(['20. Oktober 2026 Teammeeting'], {
      rangeStartMs: Date.parse('2026-10-19T00:00:00Z'),
      rangeEndMs: Date.parse('2026-10-26T00:00:00Z')
    });
    assert.equal(r2.inRange, 1, 'parsebares Label im Range zaehlt');
    assert.equal(r2.undated, 0);
  });

  test('weekViewState: Zielwoche -> clickable false; falsche Woche -> clickable true', () => {
    // 3734 (targetWeek) + 3736 (wrongWeek).
    const rendered = { startDate: '2026-10-19', endDate: '2026-10-25' };
    const target = weekViewState({ rendered, targetStart: '2026-10-19' });
    assert.equal(target.state, WEEK_VIEW_STATES.targetWeek, 'gerenderte Woche == Ziel -> targetWeek');
    assert.equal(target.clickable, false, 'Zielwoche -> kein Klick noetig');
    const wrong = weekViewState({ rendered, targetStart: '2026-11-02' });
    assert.equal(wrong.state, WEEK_VIEW_STATES.wrongWeek, 'fremde Woche -> wrongWeek');
    assert.equal(wrong.clickable, true, 'falsche Woche -> Klick erlaubt');
    // 3730 (!headerRendered -> notReady): ohne gerenderten Header.
    const nr = weekViewState({ rendered: null, targetStart: '2026-10-19' });
    assert.equal(nr.state, WEEK_VIEW_STATES.notReady, 'kein Header -> notReady');
    assert.equal(nr.ready, false);
  });

  test('affordableClicks: clickCost<=0 -> maxClicks; ohne maxClicks -> 0', () => {
    // 4186 (!clickCostMs || <=0 -> true): Klick gratis -> maxClicks.
    assert.equal(affordableClicks(5000, 0, 3), 3, 'clickCost 0 -> maxClicks');
    assert.equal(affordableClicks(5000, -1, 2), 2, 'negativer clickCost -> maxClicks');
    // 4188 (maxClicks || 0 rechts): maxClicks undefined -> 0.
    assert.equal(affordableClicks(5000, 1000), 0, 'ohne maxClicks ist nichts bezahlbar');
    // 4186 (maxClicks || 0 rechts IM Gratis-Zweig): clickCost 0, maxClicks fehlt.
    assert.equal(affordableClicks(5000, 0), 0, 'Gratis-Klick ohne maxClicks -> 0');
    // Sanity: bezahlbar.
    assert.equal(affordableClicks(5000, 1000, 4), 4, '5000/1000=5, max 4 -> 4');
  });

  test('assembleFreeBusyDiagnostics: headerReadError + eventWaitAbortReason werden angehaengt', () => {
    // 4353 (headerReadError truthy) + 4369 (eventWaitAbortReason !== null).
    const out = assembleFreeBusyDiagnostics({
      fresh: { url: 'https://x', headerCandidates: [] },
      headerReadError: 'kein Header lesbar',
      eventWaitAbortReason: 'wait-budget-exhausted'
    });
    assert.equal(out.headerReadError, 'kein Header lesbar', 'headerReadError durchgereicht');
    assert.equal(out.eventWaitAbortReason, 'wait-budget-exhausted', 'abortReason durchgereicht');
    assert.equal(out.url, 'https://x', 'base aus fresh');
    // Gegenprobe + volle Felder: alle optionen Anhaenge (4356/4359-4362/4367-4371).
    const out2 = assembleFreeBusyDiagnostics({
      early: { url: 'https://y', headerCandidates: [] },
      budget: { spent: 1 },
      navAttempts: [{ selector: 'a' }],
      eventElementsFound: 3,
      selectorUsed: 'div[role=grid]',
      rawEventLabels: ['l1', 'l2'],
      rejectionReasons: ['r1'],
      waitedForEventsMs: 120,
      eventWaitOutcome: 'rendered',
      eventWaitAbortReason: null,
      eventWaitLoadingPolls: 2,
      loadingIndicators: ['spinner']
    });
    assert.equal(out2.urlAfterNavigation, 'https://y', 'early-URL angehaengt');
    assert.deepEqual(out2.navAttempts, [{ selector: 'a' }], 'navAttempts angehaengt');
    assert.equal(out2.eventElementsFound, 3);
    assert.equal(out2.eventWaitLoadingPolls, 2);
    assert.ok(!('eventWaitAbortReason' in out2), 'null-Feld wird nicht angehaengt');
  });

  test('partitionSlotsByRange: null-Slots -> []Fallback; Slot ohne date -> no-time-pattern', () => {
    // 4610 (slots || [] rechts): null -> leer.
    assert.deepEqual(partitionSlotsByRange(null, 0, 100), { kept: [], rejected: [] }, 'null -> leer');
    // 4611 (!slot || !slot.date -> no-time-pattern).
    const res = partitionSlotsByRange([{ start: '10:00', end: '11:00' }], 0, 100);
    assert.equal(res.rejected.length, 1);
    assert.equal(res.rejected[0].reason, 'no-time-pattern', 'Slot ohne date verworfen');
    // Sanity: gueltiger Slot im Range -> kept.
    const kept = partitionSlotsByRange(
      [{ date: '2026-10-19', start: '10:00', end: '11:00' }],
      Date.parse('2026-10-19T00:00:00Z'),
      Date.parse('2026-10-20T00:00:00Z')
    );
    assert.equal(kept.kept.length, 1, 'Slot im Range behalten');
  });

  test('decodeAvailabilityView: unbekannter Code -> status unknown', () => {
    // 4897 (AVAILABILITY_STATUS_MAP[code] || 'unknown' rechts): 'Z' ist kein Key.
    const res = decodeAvailabilityView('Z', {
      startUtcIso: '2026-10-19T08:00:00Z',
      endUtcIso: '2026-10-19T09:00:00Z',
      intervalMinutes: 15
    });
    assert.ok(res.segments.length >= 1);
    assert.equal(res.segments[0].status, 'unknown', 'unbekannter Availability-Code -> unknown');
    // Sanity: bekannter Code '2' -> busy.
    const res2 = decodeAvailabilityView('2', {
      startUtcIso: '2026-10-19T08:00:00Z',
      endUtcIso: '2026-10-19T08:30:00Z',
      intervalMinutes: 15
    });
    assert.equal(res2.segments[0].status, 'busy', 'Code 2 -> busy');
  });

  test('buildGeometryEventLabel: ohne Ende -> start-only-Label', () => {
    // 1558 (e ? ... : ... false-Seite): end fehlt -> "${t}, ${s}, ${when}".
    const label = buildGeometryEventLabel({ title: 'Standup', start: '09:00', end: null, dateIso: '2026-10-19' });
    assert.ok(label, 'Label ohne Ende gebaut');
    assert.match(label, /^Standup, 09:00, /, 'start-only Form (kein "to")');
    assert.ok(!label.includes(' to '), 'kein Ende -> kein "to"-Segment');
    // Sanity: mit Ende.
    const label2 = buildGeometryEventLabel({ title: 'Standup', start: '09:00', end: '09:30', dateIso: '2026-10-19' });
    assert.match(label2, /09:00 to 09:30/, 'mit Ende -> Spanne');
  });

  test('parseMailRowTimestamp: volles Datum MIT Uhrzeit -> setHours-Zweig', () => {
    // 4650 (tm truthy -> setHours).
    const now = new Date('2026-10-01T00:00:00Z');
    const ts = parseMailRowTimestamp('Mail vom 24.09.2026 14:30', now);
    assert.equal(typeof ts, 'number');
    const d = new Date(ts);
    assert.equal(d.getHours(), 14, 'Uhrzeit aus Text uebernommen');
    assert.equal(d.getMinutes(), 30);
    // Sanity: volles Datum ohne Uhrzeit.
    const ts2 = parseMailRowTimestamp('24.09.2026', now);
    assert.equal(new Date(ts2).getHours(), 0, 'ohne Uhrzeit -> Mitternacht');
  });

  test('resolveMailboxVerification: Nicht-Array-Hints -> []Fallback', () => {
    // 4700 (Array.isArray(hints) ? hints : [] false-Seite).
    const res = resolveMailboxVerification('kein-array', 'd-velop.de');
    assert.equal(res.activeMailboxMatchesRealm, null, 'Non-Array-Hints -> unbekannt (null)');
    assert.equal(res.matchingHint, null);
    // Sanity: Array mit Treffer.
    const res2 = resolveMailboxVerification(['dave@d-velop.de'], 'd-velop.de');
    assert.equal(res2.activeMailboxMatchesRealm, true);
  });

  test('zonedTimeToUtcIso: gueltiger Offset-String -> ISO; ungültig -> null', () => {
    // 4847 (Number.isNaN(direct) ? null : ...): expliciter Offset, gueltig -> ISO.
    assert.equal(zonedTimeToUtcIso('2026-10-19T08:00:00Z'), '2026-10-19T08:00:00.000Z', 'Z-Offset -> UTC-ISO');
    // 4847 NaN-Zweig: Offset-Muster, aber ungültiges Datum -> null.
    assert.equal(zonedTimeToUtcIso('kein-datum+01:00'), null, 'ungültig mit Offset -> null');
  });

  test('formatUtcIsoInZone: falsy iso -> ""Fallback -> null', () => {
    // 5012 (iso || '' rechts): null -> Date.parse('') NaN -> null.
    assert.equal(formatUtcIsoInZone(null), null, 'null -> null');
    assert.equal(formatUtcIsoInZone(''), null, 'leer -> null');
    // Sanity: gueltig.
    assert.equal(typeof formatUtcIsoInZone('2026-10-19T08:00:00Z'), 'string');
  });

  test('isCalendarEventLabel: leerer Text -> false', () => {
    // 1192 (!text -> false).
    assert.equal(isCalendarEventLabel(''), false, 'leer -> false');
    assert.equal(isCalendarEventLabel(null), false, 'null -> false');
    // Sanity: echtes Event-Label.
    assert.equal(isCalendarEventLabel('10:00 to 11:00 Meeting'), true, 'Zeit范围 -> true');
  });

  test('parseGetScheduleResponse: valides Envelope ohne schedules -> missing-schedules', () => {
    // 4939 (!Array.isArray(schedules) -> missing-schedules).
    const res = parseGetScheduleResponse('{"data":{"getSchedule":{}}}');
    assert.equal(res.ok, false);
    assert.equal(res.errorInfo.kind, 'missing-schedules', 'schedules fehlt -> benannter Grund');
    // Sanity: echtes schedules-Array.
    const res2 = parseGetScheduleResponse('{"data":{"getSchedule":{"schedules":[{"a":1}]}}}');
    assert.equal(res2.ok, true);
    assert.equal(res2.schedules.length, 1);
  });
});