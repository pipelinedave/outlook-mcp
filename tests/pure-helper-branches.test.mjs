// Cluster B14 (2027-01-02): Blankett-Zweige der EXPORTIERTEN PURE HELPERS in
// src/owa.js (gaps-8-Liste, ~30 Records). Bestehende Tests decken die
// Happy-Paths; hier die Luecken:
//   - extractDraftFieldsFromText: null-Text (String(text || '')), Subject- und
//     From-Rolle, Header-los-Fruehreturn
//   - evaluateDraftCcState: recipients-default, Repair ohne repairedRecipients,
//     Repair-Treffer in "To"
//   - monthSpan: nicht-zahlige Jahr-/Monatsangabe, Mo-/Max-Verletzung
//   - monthsBetween: null-Begrenzungen, Monatsnummer 13
//   - addIsoDays: null-Datum, days-Fallback (Number(days || 0))
//   - isoDayList: null-Begrenzungen, umgedrehter Bereich
//   - normalizeMonthLabel: null-Text
//   - parseNavWeekRange: unbekannter Monatsname, Jahr aus now, Jahreswechsel
//     (end < start)
//   - reconcileEventWait: wait=null-Pfade (polls NaN, w={}), spaeter
//     targetUnknown-Treffer ohne Budget
//   - buildEventListFromLabels: labels=null, Duplikat, unparsebares Label
//   - intersectFreeSegments: leeres Options-Objekt, ungültiges Ende,
//     Ende vor Beginn
//   - parseConversationDateText: JAHRESLOSE compact/fullEn-Formen sind per
//     Regex NICHT matchbar (`\s+(\d{4})?\s+` verlangt >= 2 Whitespace-Runs um
//     die optionale Jahresgruppe; die Normalization kollabiert Whitespace auf
//     1) — 5042-Falsch/5051-Wahr/5055-Falsch sind therefore unerreichbar
//     (dokumentiert, kein Test).
import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import {
  extractDraftFieldsFromText,
  evaluateDraftCcState,
  monthSpan,
  monthsBetween,
  addIsoDays,
  isoDayList,
  normalizeMonthLabel,
  parseNavWeekRange,
  reconcileEventWait,
  buildEventListFromLabels,
  intersectFreeSegments,
  EVENT_WAIT_ABORT_REASONS
} from '../src/owa.js';

describe('Pure Helpers: Blankett-Zweige (Cluster B14)', () => {
  test('extractDraftFieldsFromText: null-Text, Subject-/From-Rollen, Header-los', () => {
    const leer = extractDraftFieldsFromText(null);
    assert.equal(leer.headersFound, false);
    assert.equal(leer.body, '', 'null-Text wird ueber String(text || "") zu leerem Body');
    assert.deepEqual(leer.headers, { to: [], cc: [], from: [], subject: [] });

    const mitSubject = extractDraftFieldsFromText('Subject: Projekt X\n\nBody text');
    assert.equal(mitSubject.headersFound, true);
    assert.deepEqual(mitSubject.headers.subject, ['Projekt X'], 'Subject-Landung in der subject-Rolle');
    assert.equal(mitSubject.body, 'Body text');

    const mitFrom = extractDraftFieldsFromText('From: absender@d-velop.de\nTo: partner@d-velop.de\nInhalt');
    assert.deepEqual(mitFrom.headers.from, ['absender@d-velop.de'], 'From-Landung in der from-Rolle');
    assert.deepEqual(mitFrom.headers.to, ['partner@d-velop.de']);
  });

  test('evaluateDraftCcState: recipients-default, Repair ohne repairedRecipients, Repair-To-Treffer', () => {
    const ohneRecips = evaluateDraftCcState({ requestedCc: 'partner@d-velop.de' });
    assert.equal(ohneRecips.ccPersisted, false);
    assert.equal(ohneRecips.ccRepaired, false);
    assert.deepEqual(ohneRecips.recipients, { to: [], cc: [] }, 'recipients-default bei fehlendem Feld');

    const repairOhneNeueListe = evaluateDraftCcState({
      requestedCc: 'partner@d-velop.de',
      recipients: { to: [], cc: [] },
      repair: { repaired: true }
    });
    assert.equal(repairOhneNeueListe.ccPersisted, false, 'repariert gemeldet, aber keine neue Liste -> nichts treffer');
    assert.equal(repairOhneNeueListe.ccRepaired, true);
    assert.equal('ccLocation' in repairOhneNeueListe, false, 'ohne Treffer gibt es keine Location');
    assert.deepEqual(repairOhneNeueListe.recipients, { to: [], cc: [] }, 'repairedRecipients-null faellt auf recips zurueck');

    const repairToTreffer = evaluateDraftCcState({
      requestedCc: 'partner@d-velop.de',
      recipients: { to: [], cc: [] },
      repair: { repaired: true },
      repairedRecipients: { to: ['partner@d-velop.de'], cc: [] }
    });
    assert.equal(repairToTreffer.ccPersisted, true, 'Treffer in der reparierten To-Liste');
    assert.equal(repairToTreffer.ccLocation, 'to');
  });

  test('monthSpan: ungültige Jahr-/Monatsangaben', () => {
    assert.equal(monthSpan('abc', 5), null, 'Jahr nicht zahlbar');
    assert.equal(monthSpan(2026, 'x'), null, 'Monat nicht zahlbar');
    assert.equal(monthSpan(2026, 0), null, 'Monat < 1');
    assert.equal(monthSpan(2026, 13), null, 'Monat > 12');
    assert.deepEqual(monthSpan(2026, 2), { startDate: '2026-02-01', endDate: '2026-02-28' });
  });

  test('monthsBetween: null-Begrenzungen und Monatsnummer 13', () => {
    assert.deepEqual(monthsBetween(null, null), [], 'beide Grenzen falsy -> leer');
    assert.deepEqual(monthsBetween('2026-13-01', '2026-12-01'), [], 'Monat 13 abgelehnt');
    assert.deepEqual(monthsBetween('2026-00-01', '2026-12-01'), [], 'Monat 0 abgelehnt');
    assert.deepEqual(monthsBetween('2026-01-01', '2026-13-01'), [], 'Endmonat 13 abgelehnt');
    assert.deepEqual(monthsBetween('2025-12-01', '2026-00-15'), [], 'Endmonat 0 abgelehnt');
    assert.deepEqual(monthsBetween('2026-11-20', '2027-01-10'), [
      { year: 2026, month: 11 }, { year: 2026, month: 12 }, { year: 2027, month: 1 }
    ], 'Grenuebergreifender Bereich sanity');
  });

  test('addIsoDays: null-Datum und days-Fallback', () => {
    assert.equal(addIsoDays(null, 5), null, 'null-Datum -> null (Regex-Fruehreturn)');
    assert.equal(addIsoDays('2026-01-01', null), '2026-01-01', 'days-null zaehlt als 0');
    assert.equal(addIsoDays('2026-01-30', 2), '2026-02-01', 'Monatswechsel sanity');
  });

  test('isoDayList: null-Begrenzungen und umgedrehter Bereich', () => {
    assert.deepEqual(isoDayList(null, null), [], 'beide Grenzen falsy -> leer');
    assert.deepEqual(isoDayList('2026-01-05', '2026-01-01'), [], 'Ende vor Beginn -> leer');
    assert.deepEqual(isoDayList('2026-01-30', '2026-02-02'), [
      '2026-01-30', '2026-01-31', '2026-02-01', '2026-02-02'
    ], 'Monatswechsel-Durchlauf sanity');
  });

  test('normalizeMonthLabel: null-Text', () => {
    assert.equal(normalizeMonthLabel(null), '');
    assert.equal(normalizeMonthLabel('2026 Dezember'), 'Dezember 2026', 'Jahr-zuerst-Form sanity');
  });

  test('parseNavWeekRange: unbekannter Monat, Jahr aus now, Jahreswechsel', () => {
    assert.equal(parseNavWeekRange('5–9 Xyzzy 2026'), null, 'Monatsname nicht in MONTH_NAMES');
    const jetzt = new Date(2026, 5, 15); // 15.06.2026
    assert.deepEqual(
      parseNavWeekRange('21–27 September (Week 39)', jetzt),
      { startDate: '2026-09-21', endDate: '2026-09-27' },
      'Jahr fehlt -> now.getFullYear()');
    assert.deepEqual(
      parseNavWeekRange('28–3 January 2026', jetzt),
      { startDate: '2026-01-28', endDate: '2027-01-03' },
      'Ende vor Beginn -> Jahr + 1');
  });

  test('reconcileEventWait: wait=null-Pfade und spaeter targetUnknown-Treffer', () => {
    const ohneWait = reconcileEventWait({ waitBudgetMs: 0 });
    assert.equal(ohneWait.outcome, 'budget-exhausted');
    assert.equal(ohneWait.abortReason, EVENT_WAIT_ABORT_REASONS.budgetExhausted, 'wait=null -> w={} -> Standard-Abbruch');

    const targetUnbekannt = reconcileEventWait({
      wait: { polls: 5, abortReason: EVENT_WAIT_ABORT_REASONS.targetUnknown },
      waitBudgetMs: 0
    });
    assert.equal(targetUnbekannt.outcome, 'not-found', 'targetUnknown wird auch ohne Budget-Pruefung zuerst genannt');
    assert.equal(targetUnbekannt.abortReason, EVENT_WAIT_ABORT_REASONS.targetUnknown);
  });

  test('buildEventListFromLabels: labels-null, Duplikat und Muell-Label', () => {
    const leer = buildEventListFromLabels({ labels: null });
    assert.deepEqual(leer.events, [], 'labels-null -> leere Liste (labels || []-Rechtsasta)');
    assert.equal(leer.labelCount, 0);

    const gemischt = buildEventListFromLabels({
      labels: [
        'TeamSync, 10:00 to 11:00, Wednesday, December 2, 2026, Busy',
        'TeamSync, 10:00 to 11:00, Wednesday, December 2, 2026, Busy',
        'komplett-missverstaendlich'
      ],
      defaultYear: 2026
    });
    assert.equal(gemischt.parsedCount, 1, 'Duplikat gezeded, Muell-Label nicht geparst');
    assert.equal(gemischt.labelCount, 2, 'seen zaehlt das Duplikat mit (2 eindeutige Labels)');
    assert.equal(gemischt.events.length, 1);
    assert.equal(gemischt.events[0].title, 'TeamSync');
  });

  test('intersectFreeSegments: leere Optionen, ungültiges Ende, Ende vor Beginn, gültiges Fenster', () => {
    assert.deepEqual(intersectFreeSegments([], {}), [], 'startUtcIso/endUtcIso falsy -> NaN -> leer');
    assert.deepEqual(
      intersectFreeSegments([], { startUtcIso: '2026-01-01T08:00:00Z', endUtcIso: 'kaputt' }),
      [], 'ungültiges Ende -> leer');
    assert.deepEqual(
      intersectFreeSegments([], { startUtcIso: '2026-01-02T08:00:00Z', endUtcIso: '2026-01-01T08:00:00Z' }),
      [], 'Ende vor Beginn -> leer');
    assert.deepEqual(
      intersectFreeSegments([], { startUtcIso: '2026-01-02T08:00:00Z', endUtcIso: '2026-01-02T10:00:00Z' }),
      [{ start: '2026-01-02T08:00:00.000Z', end: '2026-01-02T10:00:00.000Z', durationMinutes: 120 }],
      'gültiges Fenster ohne Belegung -> komplettes Fenster als freier Slot');
  });
});