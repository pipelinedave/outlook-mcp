import { test, describe, after } from 'node:test';
import assert from 'node:assert/strict';
import { browserManager } from '../src/browser.js';
import {
  AVAILABILITY_STATUS_MAP,
  ATTENDEE_TOTAL_BUDGET_MS,
  GET_SCHEDULE_QUERY,
  normalizeAttendeeList,
  parseJwtExp,
  isTokenUsable,
  timeZoneOffsetMs,
  zonedTimeToUtcIso,
  buildGetScheduleRequest,
  decodeAvailabilityView,
  parseGetScheduleResponse,
  parseJwtIdentity,
  intersectFreeSegments,
  formatUtcIsoInZone,
  OwaClient
} from '../src/owa.js';

// ===========================================================================
// Regressionstests: outlook_get_freebusy MIT attendees
// (getAttendeeAvailability über das OWA-GraphQL-Gateway, Live-Befund 27.10.2026).
//
// Reine Funktionen werden direkt getestet; die Methode wird gegen einen
// Fake-Page-Kontext gerufen (Token aus gecachetem Zustand, POST über
// context.request). So ist die ECHTE Produktionsmethode abgedeckt — nicht
// nur ein Duplikat der Logik.
// ===========================================================================

// --- normalizeAttendeeList ---------------------------------------------------

describe('normalizeAttendeeList', () => {
  test('extrahiert E-Mails aus freien Textformen und normalisiert lowercase', () => {
    const r = normalizeAttendeeList(['Silas Beckmann <Silas.Beckmann@D-velop.de>', 'mathis.kuenzel@d-velop.de']);
    assert.deepEqual(r.valid, ['silas.beckmann@d-velop.de', 'mathis.kuenzel@d-velop.de']);
    assert.deepEqual(r.invalid, []);
  });

  test('dedupliziert case-insensitive', () => {
    const r = normalizeAttendeeList(['a@x.de', 'A@X.DE', '  a@x.de  ']);
    assert.deepEqual(r.valid, ['a@x.de']);
  });

  test('sammelt Ungültiges in invalid, wirft NICHT', () => {
    const r = normalizeAttendeeList(['keine-mail', 42, null, '', 'x@y.de']);
    assert.deepEqual(r.valid, ['x@y.de']);
    assert.ok(r.invalid.includes('keine-mail'));
    assert.ok(r.invalid.includes('42'));
  });

  test('nicht-Array-Eingabe -> leeres Ergebnis', () => {
    assert.deepEqual(normalizeAttendeeList(undefined), { valid: [], invalid: [] });
    assert.deepEqual(normalizeAttendeeList('a@x.de'), { valid: [], invalid: [] });
  });

  test('Cap bei max Teilnehmern', () => {
    const many = Array.from({ length: 30 }, (_, i) => `p${i}@x.de`);
    const r = normalizeAttendeeList(many, 20);
    assert.equal(r.valid.length, 20);
  });
});

// --- parseJwtExp / isTokenUsable ----------------------------------------------

function makeFakeJwt(payload) {
  const b64url = (obj) => Buffer.from(JSON.stringify(obj)).toString('base64url');
  return `${b64url({ alg: 'RS256', typ: 'JWT' })}.${b64url(payload)}.SIG`;
}

describe('parseJwtExp / isTokenUsable', () => {
  test('liest exp als ms', () => {
    const exp = Math.floor(Date.now() / 1000) + 3600;
    const t = makeFakeJwt({ exp });
    const expMs = parseJwtExp(t);
    assert.ok(Math.abs(expMs - exp * 1000) < 1000);
  });

  test('ungültiger Token -> null', () => {
    assert.equal(parseJwtExp(null), null);
    assert.equal(parseJwtExp('a.b.c-nicht-base64'), null);
    assert.equal(parseJwtExp('nur-ein-string'), null);
  });

  test('isTokenUsable: gültig mit Marge, ablaufend -> false', () => {
    const fresh = makeFakeJwt({ exp: Math.floor((Date.now() + 3600 * 1000) / 1000) });
    const expiring = makeFakeJwt({ exp: Math.floor((Date.now() + 30 * 1000) / 1000) }); // < 2min Marge
    const expired = makeFakeJwt({ exp: Math.floor((Date.now() - 60 * 1000) / 1000) });
    assert.equal(isTokenUsable(fresh), true);
    assert.equal(isTokenUsable(expiring), false);
    assert.equal(isTokenUsable(expired), false);
    assert.equal(isTokenUsable(null), false);
  });

  test('parseJwtIdentity: upn/unique_name nur wenn E-Mail-artig', () => {
    const t = makeFakeJwt({ upn: 'ext-dhal@d-velop.de', unique_name: 'ext-dhal@d-velop.de', name: 'Hallmann, David' });
    const id = parseJwtIdentity(t);
    assert.equal(id.upn, 'ext-dhal@d-velop.de');
    assert.equal(id.name, 'Hallmann, David');
    const noMail = parseJwtIdentity(makeFakeJwt({ upn: 'keine-mail', name: 'X' }));
    assert.equal(noMail.upn, null);
    assert.deepEqual(parseJwtIdentity(null), {});
  });
});

// --- timeZoneOffsetMs / zonedTimeToUtcIso --------------------------------------

describe('zonedTimeToUtcIso', () => {
  test('Europe/Berlin Winterzeit (CET, UTC+1): 09:30 -> 08:30Z', () => {
    const utc = zonedTimeToUtcIso('2026-01-15T09:30:00', 'Europe/Berlin');
    assert.equal(utc, '2026-01-15T08:30:00.000Z');
  });

  test('Europe/Berlin Sommerzeit (CEST, UTC+2): 09:30 -> 07:30Z', () => {
    // 15.09.2026 liegt IN der Sommerzeit (Umstellung erst 25.10.)
    const utc = zonedTimeToUtcIso('2026-09-15T09:30:00', 'Europe/Berlin');
    assert.equal(utc, '2026-09-15T07:30:00.000Z');
  });

  test('Europe/Berlin Winterzeit (CET, UTC+1): 28.10. 09:30 -> 08:30Z', () => {
    // 28.10.2026 liegt NACH der Umstellung am 25.10.
    const utc = zonedTimeToUtcIso('2026-10-28T09:30:00', 'Europe/Berlin');
    assert.equal(utc, '2026-10-28T08:30:00.000Z');
  });

  test('Wert mit Z bleibt UTC-unverändert', () => {
    assert.equal(zonedTimeToUtcIso('2026-10-28T07:30:00Z'), '2026-10-28T07:30:00.000Z');
  });

  test('Offset-Form (+02:00) wird respektiert', () => {
    assert.equal(zonedTimeToUtcIso('2026-10-28T09:30:00+02:00'), '2026-10-28T07:30:00.000Z');
  });

  test('DST-Grenze: Sommerzeit-Tag liefert UTC+2, Winterzeit-Tag UTC+1', () => {
    // 25.10.2026: Umstellung CEST(UTC+2) -> CET(UTC+1) um 03:00
    assert.equal(timeZoneOffsetMs(Date.parse('2026-10-25T00:30:00Z'), 'Europe/Berlin'), 2 * 3600000);
    assert.equal(timeZoneOffsetMs(Date.parse('2026-10-25T01:30:00Z'), 'Europe/Berlin'), 1 * 3600000);
  });

  test('ungültig -> null', () => {
    assert.equal(zonedTimeToUtcIso(''), null);
    assert.equal(zonedTimeToUtcIso('garbage-date'), null);
  });
});

// --- buildGetScheduleRequest ----------------------------------------------------

describe('buildGetScheduleRequest', () => {
  test('baut OWA-identischen Array-Wrapper', () => {
    const body = buildGetScheduleRequest({
      userId: 'david.hallmann@d-velop.de',
      attendeeEmails: ['a@x.de', 'b@x.de'],
      startUtcIso: '2026-10-28T00:00:00.000Z',
      endUtcIso: '2026-10-28T23:59:59.999Z',
      intervalMinutes: 15
    });
    assert.ok(Array.isArray(body));
    assert.equal(body[0].operationName, 'GetSchedule');
    const input = body[0].variables.input;
    assert.equal(input.userId, 'david.hallmann@d-velop.de');
    assert.equal(input.availabilityViewInterval, 15);
    assert.deepEqual(input.schedules, ['a@x.de', 'b@x.de']);
    // dateTime OHNE Z (wie OWA selbst), timeZone UTC
    assert.equal(input.startTime.dateTime, '2026-10-28T00:00:00.000');
    assert.equal(input.endTime.dateTime, '2026-10-28T23:59:59.999');
    assert.equal(input.startTime.timeZone.name, 'UTC');
    assert.ok(body[0].query.includes('getSchedule(request: $input)'));
  });

  test('ohne userId fällt auf ersten Teilnehmer zurück', () => {
    const body = buildGetScheduleRequest({
      attendeeEmails: ['a@x.de'],
      startUtcIso: '2026-10-28T00:00:00Z',
      endUtcIso: '2026-10-28T01:00:00Z'
    });
    assert.equal(body[0].variables.input.userId, 'a@x.de');
  });

  test('GET_SCHEDULE_QUERY enthält Felder, die der Decode braucht', () => {
    for (const f of ['availabilityView', 'scheduleId', 'scheduleItems', 'workingHours', 'error']) {
      assert.ok(GET_SCHEDULE_QUERY.includes(f), `Query fehlt Feld ${f}`);
    }
  });
});

// --- decodeAvailabilityView -------------------------------------------------------

describe('decodeAvailabilityView', () => {
  const W = { startUtcIso: '2026-10-28T08:00:00.000Z', endUtcIso: '2026-10-28T09:00:00.000Z', intervalMinutes: 15 };

  test('4 Slots frei -> ein zusammengeführtes free-Segment', () => {
    const r = decodeAvailabilityView('0000', W);
    assert.equal(r.slotCount, 4);
    assert.equal(r.segments.length, 1);
    assert.equal(r.segments[0].status, 'free');
    assert.equal(r.busySegments.length, 0);
    assert.equal(r.segments[0].startUtcIso, '2026-10-28T08:00:00.000Z');
    assert.equal(r.segments[0].endUtcIso, '2026-10-28T09:00:00.000Z');
  });

  test('free->busy->tentative wird in 3 Segmente gemergt, Status-Map korrekt', () => {
    const r = decodeAvailabilityView('0021', W);
    assert.deepEqual(r.segments.map(s => s.status), ['free', 'busy', 'tentative']);
    assert.equal(r.segments[0].minutes, 30);
    assert.equal(r.segments[1].startUtcIso, '2026-10-28T08:30:00.000Z');
    assert.equal(r.segments[2].startUtcIso, '2026-10-28T08:45:00.000Z');
    assert.equal(r.busySegments.length, 2);
  });

  test('oof (3) zählt zu busySegments', () => {
    const r = decodeAvailabilityView('03', { ...W, intervalMinutes: 30 });
    assert.equal(r.busySegments.length, 1);
    assert.equal(r.busySegments[0].status, 'oof');
  });

  test('View kürzer als Fenster: Segmente enden am View-Ende (Rest fehlt ehrlich)', () => {
    const r = decodeAvailabilityView('02', W); // nur 30 min View für 60 min Fenster
    assert.equal(r.slotCount, 2);
    // Kein Clipping ans Fenster-Ende — die API lieferte nur 2 Slots:
    assert.equal(r.segments[r.segments.length - 1].endUtcIso, '2026-10-28T08:30:00.000Z');
    assert.equal(r.segments[0].minutes, 15);
  });

  test('View länger als Fenster: wird auf Fenster geclippt', () => {
    const r = decodeAvailabilityView('0000000000', W);
    assert.equal(r.segments[0].endUtcIso, W.endUtcIso);
  });

  test('ungültige Eingaben -> leere Segmente (kein Throw)', () => {
    assert.equal(decodeAvailabilityView('', W).segments.length, 0);
    assert.equal(decodeAvailabilityView(null, W).segments.length, 0);
    assert.equal(decodeAvailabilityView('0000', {}).segments.length, 0);
    assert.equal(decodeAvailabilityView('0000', { startUtcIso: 'x', endUtcIso: 'y' }).segments.length, 0);
  });

  test('AVAILABILITY_STATUS_MAP deckt 0-4 ab', () => {
    assert.deepEqual(AVAILABILITY_STATUS_MAP, { 0: 'free', 1: 'tentative', 2: 'busy', 3: 'oof', 4: 'workingElsewhere' });
  });
});

// --- parseGetScheduleResponse -----------------------------------------------------

describe('parseGetScheduleResponse', () => {
  const SCHEDULES = [{ scheduleId: 'a@x.de', availabilityView: '00', error: null, scheduleItems: [], workingHours: null }];

  test('Array-Wrapper (OWA-Format)', () => {
    const text = JSON.stringify([{ data: { getSchedule: { schedules: SCHEDULES } } }]);
    const r = parseGetScheduleResponse(text);
    assert.equal(r.ok, true);
    assert.equal(r.schedules.length, 1);
    assert.equal(r.schedules[0].scheduleId, 'a@x.de');
  });

  test('nacktes Objekt (Fallback)', () => {
    const r = parseGetScheduleResponse(JSON.stringify({ data: { getSchedule: { schedules: SCHEDULES } } }));
    assert.equal(r.ok, true);
  });

  test('GraphQL-Errors -> ok:false mit errorInfo', () => {
    const r = parseGetScheduleResponse(JSON.stringify([{ errors: [{ message: 'Access denied' }] }]));
    assert.equal(r.ok, false);
    assert.equal(r.errorInfo.kind, 'graphql-errors');
    assert.equal(r.errorInfo.errors[0].message, 'Access denied');
  });

  test('Nicht-JSON -> ok:false, kind non-json', () => {
    const r = parseGetScheduleResponse('<html>401</html>');
    assert.equal(r.ok, false);
    assert.equal(r.errorInfo.kind, 'non-json');
  });

  test('fehlende schedules -> ok:false, kind missing-schedules', () => {
    const r = parseGetScheduleResponse(JSON.stringify([{ data: {} }]));
    assert.equal(r.ok, false);
    assert.equal(r.errorInfo.kind, 'missing-schedules');
  });

  test('leere Eingabe -> ok:false (kein Throw)', () => {
    assert.equal(parseGetScheduleResponse('').ok, false);
    assert.equal(parseGetScheduleResponse(null).ok, false);
  });
});

// --- intersectFreeSegments ---------------------------------------------------------

describe('intersectFreeSegments', () => {
  const W = { startUtcIso: '2026-10-28T08:00:00.000Z', endUtcIso: '2026-10-28T10:00:00.000Z' };
  // Fenster 08:00-10:00, 4 Viertelstunden-Paare:
  // A busy 08:30-09:00 | B busy 09:00-09:30  -> gemeinsam frei 09:30-10:00 (+ 08:00-08:30)
  const busyA = [{ startUtcIso: '2026-10-28T08:30:00.000Z', endUtcIso: '2026-10-28T09:00:00.000Z' }];
  const busyB = [{ startUtcIso: '2026-10-28T09:00:00.000Z', endUtcIso: '2026-10-28T09:30:00.000Z' }];

  test('Schnittmenge zweier Teilnehmer', () => {
    const r = intersectFreeSegments([busyA, busyB], { ...W, minDurationMinutes: 15 });
    assert.deepEqual(r, [
      { start: '2026-10-28T08:00:00.000Z', end: '2026-10-28T08:30:00.000Z', durationMinutes: 30 },
      { start: '2026-10-28T09:30:00.000Z', end: '2026-10-28T10:00:00.000Z', durationMinutes: 30 }
    ]);
  });

  test('keine gemeinsame Lücke -> leere Liste', () => {
    const busyC = [
      { startUtcIso: '2026-10-28T08:00:00.000Z', endUtcIso: '2026-10-28T09:00:00.000Z' }
    ];
    const r = intersectFreeSegments([busyA, busyB, busyC], { ...W, minDurationMinutes: 15 });
    // busyC lässt 09:00-10:00 frei; B ist 09:00-09:30 busy -> Schnitt: 09:30-10:00
    assert.deepEqual(r, [{ start: '2026-10-28T09:30:00.000Z', end: '2026-10-28T10:00:00.000Z', durationMinutes: 30 }]);
  });

  test('minDuration filtert kurze Reste', () => {
    const busyD = [{ startUtcIso: '2026-10-28T08:00:00.000Z', endUtcIso: '2026-10-28T08:15:00.000Z' }];
    const r = intersectFreeSegments([busyA, busyD], { ...W, minDurationMinutes: 20 });
    // frei: 08:15-08:30 (15min, gefiltert), 09:00-10:00
    assert.deepEqual(r, [{ start: '2026-10-28T09:00:00.000Z', end: '2026-10-28T10:00:00.000Z', durationMinutes: 60 }]);
  });

  test('überlappende Busy-Intervalle desselben Teilnehmers werden gemergt', () => {
    const busyOverlap = [
      { startUtcIso: '2026-10-28T08:00:00.000Z', endUtcIso: '2026-10-28T08:45:00.000Z' },
      { startUtcIso: '2026-10-28T08:30:00.000Z', endUtcIso: '2026-10-28T09:30:00.000Z' }
    ];
    const r = intersectFreeSegments([busyOverlap], { ...W, minDurationMinutes: 15 });
    assert.deepEqual(r, [{ start: '2026-10-28T09:30:00.000Z', end: '2026-10-28T10:00:00.000Z', durationMinutes: 30 }]);
  });

  test('ohne Busy-Listen: ganzes Fenster frei', () => {
    const r = intersectFreeSegments([[], []], { ...W, minDurationMinutes: 15 });
    assert.deepEqual(r, [{ start: W.startUtcIso, end: W.endUtcIso, durationMinutes: 120 }]);
  });
});

// --- formatUtcIsoInZone ------------------------------------------------------------

describe('formatUtcIsoInZone', () => {
  test('formatiert de-DE Lokalzeit', () => {
    // 28.10.2026 = CET (UTC+1) nach der Umstellung am 25.10.
    assert.equal(formatUtcIsoInZone('2026-10-28T07:30:00.000Z', 'Europe/Berlin'), '28.10.2026, 08:30');
  });
  test('ungültig -> null', () => {
    assert.equal(formatUtcIsoInZone('nope'), null);
  });
});

// --- getAttendeeAvailability (echte Methode, Fake-Kontext) ---------------------------

describe('OwaClient.getAttendeeAvailability (Fake-Kontext)', () => {
  const TOKEN = makeFakeJwt({ exp: Math.floor((Date.now() + 3600 * 1000) / 1000) });
  const GRAPHQL_URL = 'https://outlook.cloud.microsoft/outlookgatewayb2/graphql';
  const GOOD_RESPONSE = JSON.stringify([{
    data: {
      getSchedule: {
        schedules: [
          {
            scheduleId: 'silas.beckmann@d-velop.de',
            availabilityView: '0022000000',
            error: null,
            scheduleItems: [{ status: 'Busy', startTime: { dateTime: '2026-10-28T08:30:00Z' }, endTime: { dateTime: '2026-10-28T09:00:00Z' }, subject: 'Daily', isPrivate: false }],
            workingHours: { daysOfWeek: ['Monday'], startTime: '08:00:00', endTime: '17:00:00', timeZone: { name: 'W. Europe Standard Time', bias: 0 } }
          },
          {
            scheduleId: 'extern@other.com',
            availabilityView: '',
            error: { message: 'Recipient not found', responseCode: 'ErrorMailRecipientNotFound' },
            scheduleItems: [],
            workingHours: null
          }
        ]
      }
    }
  }]);

  // browserManager.ensureContext patchen (wie in getfreebusy-result.test.mjs):
  // die echte Methode holt darüber die Seite; hier kommt der Fake zurück.
  const origEnsure = browserManager.ensureContext;
  after(() => { browserManager.ensureContext = origEnsure; });

  function fakePageContext({ posts = [], statusFactory = null } = {}) {
    const request = {
      post: async (url, opts) => {
        posts.push({ url, opts });
        if (statusFactory) return statusFactory(posts.length);
        return { status: () => 200, text: async () => GOOD_RESPONSE };
      }
    };
    const page = { context: () => ({ request }) };
    return { page, posts };
  }

  function clientWithCache() {
    const client = new OwaClient('d-velop.de');
    client._scheduleToken = TOKEN;
    client._scheduleTokenExpMs = parseJwtExp(TOKEN);
    client._scheduleGraphqlUrl = GRAPHQL_URL;
    client._scheduleUserId = 'david.hallmann@d-velop.de';
    return client;
  }

  test('Erfolgsfall: Decodierung, Teilnehmer-Fehler isoliert, POST-Body korrekt', async () => {
    const posts = [];
    const { page } = fakePageContext({ posts });
    browserManager.ensureContext = async () => ({ page });
    const client = clientWithCache();
    const res = await client.getAttendeeAvailability({
      attendees: ['silas.beckmann@d-velop.de', 'extern@other.com'],
      start: '2026-10-28T08:00:00',
      end: '2026-10-28T08:50:00',
      intervalMinutes: 15
    });
    assert.equal(res.status, 'ok');
    assert.equal(res.attendees.length, 2);

    const silas = res.attendees[0];
    assert.equal(silas.email, 'silas.beckmann@d-velop.de');
    assert.equal(silas.error, null);
    // Fenster: 08:00-08:50 Berlin = 07:00-07:50Z. View '0022000000' (15-min-Slots):
    // 07:00-07:30 frei, 07:30-08:00 busy (2 Slots gemergt) -> auf 07:50Z geclippt.
    assert.equal(silas.busySlots.length, 1);
    assert.equal(silas.busySlots[0].status, 'busy');
    assert.equal(silas.busySlots[0].start, '2026-10-28T07:30:00.000Z');
    assert.equal(silas.busySlots[0].end, '2026-10-28T07:50:00.000Z');
    assert.ok(silas.busySlots[0].startLocal.includes('08:30'));
    assert.equal(silas.scheduleItems.length, 1);
    assert.ok(res.window.startUtc.endsWith('Z'));

    const ext = res.attendees[1];
    assert.ok(ext.error);
    assert.equal(ext.error.responseCode, 'ErrorMailRecipientNotFound');
    assert.equal(ext.busySlots.length, 0);

    // POST-Verifikation: exakt 1 Call, korrekter Body
    assert.equal(posts.length, 1);
    assert.equal(posts[0].url, GRAPHQL_URL);
    const sent = posts[0].opts.data[0];
    assert.equal(sent.variables.input.userId, 'david.hallmann@d-velop.de');
    assert.deepEqual(sent.variables.input.schedules, ['silas.beckmann@d-velop.de', 'extern@other.com']);
    assert.ok(posts[0].opts.headers['Authorization'].startsWith('Bearer '));
    assert.equal(res.diagnostics.httpStatus, 200);
    assert.equal(res.note.includes('WARNUNG'), true, 'note muss Teilnehmer-Fehler erwähnen');
  });

  test('401 -> Token-Refresh (force capture) -> Retry erfolgreich', async () => {
    const posts = [];
    let call = 0;
    const { page } = fakePageContext({
      posts,
      statusFactory: () => {
        call++;
        if (call === 1) return { status: () => 401, text: async () => '' };
        return { status: () => 200, text: async () => GOOD_RESPONSE };
      }
    });
    browserManager.ensureContext = async () => ({ page });

    const client = clientWithCache();
    // Cached Token "abgelaufen": der Boot-Capture ist Live-verifiziert
    // (Probe 5/6) und im Unit-Test nicht abbildbar — hier wird der Capture
    // deterministisch simuliert (Erst-Call: boot, nach 401: force-refresh).
    // Patch-Signatur: (page, options) — force kommt aus dem ZWEITEN Argument.
    client.captureScheduleToken = async (pageArg, { force } = {}) => {
      client._scheduleToken = TOKEN;
      client._scheduleTokenExpMs = parseJwtExp(TOKEN);
      client._scheduleGraphqlUrl = GRAPHQL_URL;
      return { token: TOKEN, userId: 'david.hallmann@d-velop.de', url: GRAPHQL_URL, source: force ? 'refresh' : 'boot' };
    };
    // Erster Token-Cache unbrauchbar machen, damit überhaupt gecaptet wird:
    client._scheduleToken = makeFakeJwt({ exp: Math.floor((Date.now() - 5000) / 1000) });
    client._scheduleTokenExpMs = parseJwtExp(client._scheduleToken);

    const res = await client.getAttendeeAvailability({
      attendees: ['silas.beckmann@d-velop.de'],
      start: '2026-10-28T08:00:00',
      end: '2026-10-28T09:00:00'
    });
    assert.equal(res.status, 'ok', 'Retry nach Token-Refresh muss Erfolg liefern');
    assert.equal(posts.length, 2, 'Erst-Call 401 + Retry');
    assert.equal(res.diagnostics.httpStatus, 200);
    assert.equal(res.diagnostics.tokenSource, 'refresh');
  });

  test('Gateway 500 -> strukturiertes errorResult (kein Throw)', async () => {
    const { page } = fakePageContext({
      statusFactory: () => ({ status: () => 500, text: async () => 'boom' })
    });
    browserManager.ensureContext = async () => ({ page });
    const client = clientWithCache();
    const res = await client.getAttendeeAvailability({
      attendees: ['a@x.de'], start: '2026-10-28T08:00:00', end: '2026-10-28T09:00:00'
    });
    assert.equal(res.status, 'error');
    assert.ok(res.error.includes('500'));
    assert.ok(res.diagnostics.usedMs < ATTENDEE_TOTAL_BUDGET_MS + 1000);
  });

  test('GraphQL-Errors in 200-Antwort -> errorResult mit errorInfo', async () => {
    const { page } = fakePageContext({
      statusFactory: () => ({ status: () => 200, text: async () => JSON.stringify([{ errors: [{ message: 'denied' }] }]) })
    });
    browserManager.ensureContext = async () => ({ page });
    const client = clientWithCache();
    const res = await client.getAttendeeAvailability({
      attendees: ['a@x.de'], start: '2026-10-28T08:00:00', end: '2026-10-28T09:00:00'
    });
    assert.equal(res.status, 'error');
    assert.equal(res.diagnostics.errorInfo.kind, 'graphql-errors');
  });

  test('POST-Exception -> errorResult (kein Throw)', async () => {
    const request = { post: async () => { throw new Error('network down'); } };
    const page = { context: () => ({ request }) };
    browserManager.ensureContext = async () => ({ page });
    const client = clientWithCache();
    const res = await client.getAttendeeAvailability({
      attendees: ['a@x.de'], start: '2026-10-28T08:00:00', end: '2026-10-28T09:00:00'
    });
    assert.equal(res.status, 'error');
    assert.ok(res.error.includes('network down'));
  });

  test('Parametervalidierung wirft (wie getFreeBusy)', async () => {
    const client = clientWithCache();
    await assert.rejects(() => client.getAttendeeAvailability({ attendees: [], start: '2026-10-28', end: '2026-10-28' }), /attendees/);
    await assert.rejects(() => client.getAttendeeAvailability({ attendees: ['keine-mail'], start: '2026-10-28', end: '2026-10-28' }), /gültige E-Mail/);
    await assert.rejects(() => client.getAttendeeAvailability({ attendees: ['a@x.de'], start: '', end: '2026-10-28' }), /start/);
    await assert.rejects(() => client.getAttendeeAvailability({ attendees: ['a@x.de'], start: '2026-10-28T10:00:00', end: '2026-10-28T09:00:00' }), /nach "start"/);
  });

  test('Date-only window, invalid interval and non-array schedule fields use safe defaults', async () => {
    const posts = [];
    const { page } = fakePageContext({
      posts,
      statusFactory: () => ({
        status: () => 200,
        text: async () => JSON.stringify([{
          data: { getSchedule: { schedules: [{ scheduleId: 'a@x.de', availabilityView: '', scheduleItems: null }] } }
        }])
      })
    });
    browserManager.ensureContext = async () => ({ page });
    const res = await clientWithCache().getAttendeeAvailability({
      attendees: ['a@x.de'], start: '2026-10-28', end: '2026-10-28', intervalMinutes: 'not-a-number'
    });

    assert.equal(res.status, 'ok');
    assert.equal(res.intervalMinutes, 15);
    assert.equal(res.start, '2026-10-28T00:00:00');
    assert.equal(res.end, '2026-10-28T23:59:59.999');
    assert.deepEqual(res.attendees[0].scheduleItems, []);
    assert.equal(posts[0].opts.data[0].variables.input.availabilityViewInterval, 15);
  });

  test('Browser-Kontext und Token-Capture-Fehler sind strukturierte Fehler', async () => {
    const client = clientWithCache();
    browserManager.ensureContext = async () => { throw new Error('context closed'); };
    const noContext = await client.getAttendeeAvailability({
      attendees: ['a@x.de'], start: '2026-10-28T08:00:00', end: '2026-10-28T09:00:00'
    });
    assert.equal(noContext.status, 'error');
    assert.match(noContext.error, /context closed/);

    const { page } = fakePageContext();
    browserManager.ensureContext = async () => ({ page });
    client._scheduleToken = null;
    client.captureScheduleToken = async () => ({ token: null, error: 'capture failed', source: 'boot' });
    const noToken = await client.getAttendeeAvailability({
      attendees: ['a@x.de'], start: '2026-10-28T08:00:00', end: '2026-10-28T09:00:00'
    });
    assert.equal(noToken.status, 'error');
    assert.match(noToken.error, /capture failed/);
  });

  test('401 with failed refresh returns explicit authentication error', async () => {
    const { page } = fakePageContext({
      statusFactory: () => ({ status: () => 401, text: async () => '' })
    });
    browserManager.ensureContext = async () => ({ page });
    const client = clientWithCache();
    client.captureScheduleToken = async (_page, { force } = {}) => force
      ? { token: null, error: 'refresh unavailable', source: 'refresh-failed' }
      : { token: TOKEN, userId: 'david.hallmann@d-velop.de', source: 'boot' };

    const res = await client.getAttendeeAvailability({
      attendees: ['a@x.de'], start: '2026-10-28T08:00:00', end: '2026-10-28T09:00:00'
    });
    assert.equal(res.status, 'error');
    assert.match(res.error, /HTTP 401.*refresh unavailable/);
    assert.equal(res.diagnostics.tokenSource, 'refresh-failed');
  });

  test('403 retries with refreshed credentials and decodes private/missing schedule fields', async () => {
    const posts = [];
    const { page } = fakePageContext({
      posts,
      statusFactory: (call) => call === 1
        ? { status: () => 403, text: async () => '' }
        : {
          status: () => 200,
          text: async () => JSON.stringify([{
            data: { getSchedule: { schedules: [{
              email: { address: 'fallback@x.de' },
              availabilityView: '2',
              scheduleItems: [{ status: 'Busy', startTime: {}, endTime: {}, isPrivate: true }, {}]
            }] } }
          }])
        }
    });
    browserManager.ensureContext = async () => ({ page });
    const client = clientWithCache();
    const forces = [];
    client.captureScheduleToken = async (_page, { force } = {}) => {
      forces.push(Boolean(force));
      return { token: TOKEN, userId: 'david.hallmann@d-velop.de', source: force ? 'refresh' : 'boot' };
    };
    client._scheduleToken = null;

    const res = await client.getAttendeeAvailability({
      attendees: ['a@x.de'], start: '2026-10-28T08:00:00', end: '2026-10-28T09:00:00', intervalMinutes: 60
    });

    assert.equal(res.status, 'ok');
    assert.deepEqual(forces, [false, true]);
    assert.equal(posts.length, 2);
    assert.equal(res.diagnostics.tokenSource, 'refresh');
    assert.equal(res.attendees[0].email, 'fallback@x.de');
    assert.equal(res.attendees[0].scheduleItems[0].subject, null);
    assert.equal(res.attendees[0].scheduleItems[0].start, null);
    assert.equal(res.attendees[0].scheduleItems[1].status, null);
    assert.equal(res.attendees[0].scheduleItems[1].isPrivate, false);
    assert.ok(res.note.includes('Alle Teilnehmer ohne API-Fehler'));
  });

  test('Gateway 200 with empty body and unexpected schedule fields degrades safely', async () => {
    const { page } = fakePageContext({
      statusFactory: () => ({ status: () => 200, text: async () => '' })
    });
    browserManager.ensureContext = async () => ({ page });
    const res = await clientWithCache().getAttendeeAvailability({
      attendees: ['a@x.de'], start: '2026-10-28T08:00:00', end: '2026-10-28T09:00:00'
    });
    assert.equal(res.status, 'error');
    assert.match(res.error, /nicht verwertbar/);
  });

  test('empty schedules yield empty availability and safely fall back to cached user identity', async () => {
    const { page } = fakePageContext({
      statusFactory: () => ({
        status: () => 200,
        text: async () => JSON.stringify([{ data: { getSchedule: { schedules: [] } } }])
      })
    });
    browserManager.ensureContext = async () => ({ page });
    const client = clientWithCache();
    client._scheduleTokenExpMs = 0;
    client.captureScheduleToken = async () => ({ token: TOKEN, source: 'boot' });

    const res = await client.getAttendeeAvailability({
      attendees: ['a@x.de'], start: '2026-10-28T08:00:00', end: '2026-10-28T09:00:00'
    });

    assert.equal(res.status, 'ok');
    assert.deepEqual(res.attendees, []);
    assert.equal(res.count, 0);
    assert.equal(res.diagnostics.userId, 'david.hallmann@d-velop.de');
    assert.ok(res.note.includes('Alle Teilnehmer ohne API-Fehler'));
  });
});

// ===========================================================================
// Batch 7d: captureScheduleToken — Bearer-Token-Mitschnitt beim Kalender-Boot
// (Luecken 6880-6955). Die Methode bekommt die page DIREKT (nicht ueber
// ensureContext), ein minimales Fake mit on/off/goto/waitForTimeout genuegt.
// Die Wartephase endet entweder ueber den Token-Fang (im ersten
// waitForTimeout gefeuert) oder ueber einen Date.now-Warp (No-Token-Fall).
// ===========================================================================
describe('captureScheduleToken (Batch 7d)', () => {
  const makeJwt = (claims) =>
    'eyJhbGciOiJIUzI1NiJ9.' + Buffer.from(JSON.stringify(claims)).toString('base64url') + '.signatur';

  test('Budget aufgebraucht -> ehrliche Fehler-Rueckgabe, Seite wird nicht angefasst', async () => {
    const client = new OwaClient('d-velop.de');
    const r1 = await client.captureScheduleToken({}, { remaining: () => 0 });
    assert.equal(r1.token, null);
    assert.match(r1.error, /Kein Zeitbudget/);
    // slice < minSlice (2000) -> phaseBudgetMs liefert ebenfalls 0
    const r2 = await client.captureScheduleToken({}, { remaining: () => 1500 });
    assert.equal(r2.token, null);
    assert.match(r2.error, /Kein Zeitbudget/);
  });

  test('Boot-Erfolg: Token + URL + userId aus dem nachgelesenen Request-Body', async () => {
    const jwt = makeJwt({ exp: Math.floor(Date.now() / 1000) + 3600, upn: 'ext-dhal@d-velop.de' });
    let reqHandler = null;
    let fired = false;
    let pdCalls = 0;
    const page = {
      on: (ev, h) => { if (ev === 'request') reqHandler = h; },
      off: () => {},
      goto: async () => {},
      waitForTimeout: async () => {
        if (reqHandler && !fired) {
          fired = true;
          // Erster postData-Aufruf (im Request-Event) liefert NICHTS,
          // der Nachlese-Durchlauf findet die userId.
          reqHandler({
            url: () => 'https://outlook.office.com/outlookgatewayb2/graphql',
            headers: () => ({ authorization: 'Bearer ' + jwt }),
            postData: () => (++pdCalls === 1 ? '' : '{"variables":{"userId":"user-9"}}')
          });
        }
      }
    };
    const client = new OwaClient('d-velop.de');
    const res = await client.captureScheduleToken(page, { remaining: () => 60000 });
    assert.equal(res.token, jwt);
    assert.equal(res.userId, 'user-9', 'userId kommt aus der postData-Nachlese');
    assert.equal(res.url, 'https://outlook.office.com/outlookgatewayb2/graphql');
    assert.equal(res.source, 'boot');
    assert.equal(client._scheduleToken, jwt);
    assert.equal(client._scheduleUserId, 'user-9');
  });

  test('Kein GraphQL-Call gefangen -> ehrliche Fehler-Rueckgabe (Warp beendet die Wartephase)', async () => {
    const realNow = Date.now;
    let warped = false;
    const page = {
      on: () => {},
      off: () => {},
      goto: async () => {},
      waitForTimeout: async () => {
        if (!warped) {
          warped = true;
          Date.now = () => realNow() + 5000; // jenseits des waitEnd (Budget 2500)
        }
      }
    };
    try {
      const client = new OwaClient('d-velop.de');
      const res = await client.captureScheduleToken(page, { remaining: () => 2500 });
      assert.equal(res.token, null);
      assert.match(res.error, /Kein GraphQL-Call mit Bearer-Token/);
    } finally {
      Date.now = realNow;
    }
  });

  test('userId aus JWT-Claim + URL-Fallback + source refresh bei force', async () => {
    const jwt = makeJwt({ exp: Math.floor(Date.now() / 1000) + 3600, upn: 'ext-dhal@d-velop.de' });
    let reqHandler = null;
    let fired = false;
    const page = {
      on: (ev, h) => { reqHandler = h; },
      off: () => {},
      goto: async () => {},
      waitForTimeout: async () => {
        if (!fired) {
          fired = true;
          reqHandler({
            url: () => 'outlookgatewayb2/graphql', // ohne Schema -> new URL wirft
            headers: () => ({ authorization: 'Bearer ' + jwt }),
            postData: () => '' // liefert nie eine userId
          });
        }
      }
    };
    const client = new OwaClient('d-velop.de');
    const res = await client.captureScheduleToken(page, { remaining: () => 60000, force: true });
    assert.equal(res.token, jwt);
    assert.equal(res.userId, 'ext-dhal@d-velop.de', 'userId faellt auf den JWT-upn-Claim zurueck');
    assert.equal(res.url, 'https://outlook.cloud.microsoft/outlookgatewayb2/graphql', 'unparsebare URL -> Fallback');
    assert.equal(res.source, 'refresh');
  });
});

// ===========================================================================
// Cluster B12 (2027-01-02): captureScheduleToken — die Request-Handler-
// und Nachlese-Zweige, die Batch 7d nicht trifft (gaps-7):
//   - onReq (6911): 6913 (url() null -> ''), 6914 (Nicht-GraphQL-URL),
//     6923 beide Seiten (userId nur erster Treffer), 6924 (Catch),
//     6932 (realm-falsch -> neutrale Kalender-URL)
//   - Nachlese (6940-6947): 6943-Rechtsasta (postData als String, nicht
//     Function), 6946 (werfende postData im Nachlese-Durchlauf)
//   - 6950: page.off wirft -> Catch
//   - 6961: Token ohne exp -> _scheduleTokenExpMs 0
//   - 6966: unique_name-Claim-Mitte und null-Rechtsasta der userId-Kaskade
// ===========================================================================
describe('captureScheduleToken (Cluster B12: onReq- und Nachlese-Zweige)', () => {
  const GQL = 'https://outlook.office.com/outlookgatewayb2/graphql';
  const makeJwt = (claims) =>
    'eyJhbGciOiJIUzI1NiJ9.' + Buffer.from(JSON.stringify(claims)).toString('base64url') + '.signatur';
  const expJwt = () => makeJwt({ exp: Math.floor(Date.now() / 1000) + 3600, upn: 'ext-dhal@d-velop.de' });

  test('onReq: Nicht-GraphQL ignoriert, url null/wirft, userId = erster Treffer; realm-falsch', async () => {
    const jwt = expJwt();
    const reqs = [
      { url: () => 'https://example.com/other', headers: () => ({}), postData: () => '' },
      { url: () => null, headers: () => ({}), postData: () => '' },
      { url: () => { throw new Error('request weg'); } },
      { url: () => GQL, headers: () => ({ authorization: 'Bearer ' + jwt }), postData: () => '' },
      { url: () => GQL, headers: () => ({}), postData: () => '{"variables":{"userId":"user-first"}}' },
      { url: () => GQL, headers: () => ({}), postData: () => '{"variables":{"userId":"user-second"}}' }
    ];
    const page = {
      on: (ev, h) => { if (ev === 'request') reqs.forEach(h); },
      off: () => {},
      goto: async () => {},
      waitForTimeout: async () => {}
    };
    const client = new OwaClient(''); // realm-falsch -> neutrale Kalender-URL (6932)
    const res = await client.captureScheduleToken(page, { remaining: () => 60000 });
    assert.equal(res.token, jwt);
    assert.equal(res.userId, 'user-first', 'spatere userId-Treffer werden nicht mehr ignored, aber auch nicht ueberschrieben');
    assert.equal(res.source, 'boot');
  });

  test('Nachlese: String-postData (kein Function), werfende postData, page.off wirft', async () => {
    const jwt = expJwt();
    const reqs = [
      { url: () => GQL, headers: () => ({ authorization: 'Bearer ' + jwt }), postData: () => '' },
      { url: () => GQL, headers: () => ({}), postData: () => { throw new Error('body weg'); } },
      // postData als STRING-Property: im Request-Event wirft der Aufruf
      // (6921 -> Catch 6924), in der Nachlese wird der Wert direkt gelesen.
      { url: () => GQL, headers: () => ({}), postData: '{"variables":{"userId":"user-str"}}' }
    ];
    const page = {
      on: (ev, h) => { if (ev === 'request') reqs.forEach(h); },
      off: () => { throw new Error('off-boom'); }, // 6950-Catch
      goto: async () => {},
      waitForTimeout: async () => {}
    };
    const client = new OwaClient('d-velop.de');
    const res = await client.captureScheduleToken(page, { remaining: () => 60000 });
    assert.equal(res.token, jwt);
    assert.equal(res.userId, 'user-str', 'userId kommt aus der String-postData in der Nachlese');
  });

  test('userId-Kaskade: unique_name-Claim; Token ohne exp und ohne Claims', async () => {
    const runWith = async (jwt) => {
      const page = {
        on: (ev, h) => {
          if (ev === 'request') h({ url: () => GQL, headers: () => ({ authorization: 'Bearer ' + jwt }), postData: () => '' });
        },
        off: () => {},
        goto: async () => {},
        waitForTimeout: async () => {}
      };
      const client = new OwaClient('d-velop.de');
      const res = await client.captureScheduleToken(page, { remaining: () => 60000 });
      return { client, res };
    };
    // Token OHNE exp: parseJwtExp -> null -> _scheduleTokenExpMs 0 (6961 rechts).
    const r1 = await runWith(makeJwt({ unique_name: 'ext-other@d-velop.de' }));
    assert.equal(r1.res.userId, 'ext-other@d-velop.de', 'unique_name-Claim (parseJwtIdentity)');
    assert.equal(r1.client._scheduleTokenExpMs, 0, 'Token ohne exp -> Ablauf 0');
    const r2 = await runWith(makeJwt({}));
    assert.equal(r2.res.userId, null, 'ohne Claims bleibt die userId offen (null, wie das Cache-Feld)');
    assert.equal(r2.client._scheduleUserId, null);
  });
});
