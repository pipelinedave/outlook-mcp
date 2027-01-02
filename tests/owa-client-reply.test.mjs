import { test, describe, beforeEach, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import { OwaClient } from '../src/owa.js';
import { browserManager } from '../src/browser.js';

// Batch 5 der Outlook-Coverage-Kampagne: replyDraft (~675 Zeilen).
//
// replyDraft spiegelt createDraft (Editor-Erkennung, Injection, CC-Merge,
// Ctrl+S, verifyPersistedDraftBody, Signatur-Re-Poll) plus Reply-spezifika:
// drei Ziel-Lokalisierungspfade (query/targetId/ohne), REPLY-ZIEL-ASSERTION,
// Reply-All-Empfaenger-Verifikation und die ehrliche Return-Kaskade.
//
// Testtechnik: Fake-Page mit Selektor-Routing (waitForSelector/$/$$),
// gestubte Nachbar-Methoden am Client-Instanz (getPage, _injectBodyText,
// verifyPersistedDraftBody, _populateComposeCc, ...). Global-Stubbing fuer
// document/window (caretPlaced + evaluate-Callbacks) und browserManager.getContext
// mit Restore in afterEach. Signatur-Tests nutzen das echte
// signature-templates.json (Realm 'd-velop.de' -> mailto-Marker).

const PRE_TEXT = 'Ursprungs-Verlauf: Geht ja klar.\n\n> Originalmail';
const BODY = 'Alles klar, ichuemme mir das bis Mittag.';

// ---------------------------------------------------------------------------
// Globale DOM-Fakes (Default) — Tests ueberschreiben bei Bedarf direkt
// ---------------------------------------------------------------------------
const DEFAULT_DOC = () => ({
  querySelectorAll: () => [],
  querySelector: () => null,
  createRange: () => ({ setStart() {}, collapse() {} }),
  body: { innerText: '' }
});
const DEFAULT_WIN = () => ({
  getSelection: () => ({ removeAllRanges() {}, addRange() {} })
});

let prevDoc, prevWin, prevGetContext, hadGetContext;
beforeEach(() => {
  prevDoc = globalThis.document;
  prevWin = globalThis.window;
  globalThis.document = DEFAULT_DOC();
  globalThis.window = DEFAULT_WIN();
  hadGetContext = Object.prototype.hasOwnProperty.call(browserManager, 'getContext');
  prevGetContext = browserManager.getContext;
  browserManager.getContext = () => null;
});
afterEach(() => {
  if (prevDoc === undefined) delete globalThis.document; else globalThis.document = prevDoc;
  if (prevWin === undefined) delete globalThis.window; else globalThis.window = prevWin;
  if (hadGetContext) browserManager.getContext = prevGetContext;
  else delete browserManager.getContext;
});

// ---------------------------------------------------------------------------
// Handle-Fabriken
// ---------------------------------------------------------------------------
function makeButton(attrs, text) {
  const b = {
    _attrs: attrs, _text: text, _clicked: false, _onClick: null,
    getAttribute: async (a) => (a in attrs ? attrs[a] : null),
    innerText: async () => b._text,
    click: async () => { b._clicked = true; if (b._onClick) await b._onClick(); }
  };
  return b;
}

function makeRow(attrs, text) {
  const r = {
    _attrs: attrs, _text: text, _clicked: false,
    getAttribute: async (a) => (a in r._attrs ? r._attrs[a] : null),
    innerText: async () => r._text,
    click: async () => { r._clicked =true; }
  };
  return r;
}

function makeSearchInput() {
  const s = { _clicked: false, fills: [], typed: [],
    click: async () => { s._clicked = true; },
    fill: async (v) => { s.fills.push(v); },
    type: async (v) => { s.typed.push(v); } };
  return s;
}

function makePane(subject) {
  return { _subject: subject, $eval: async () => subject };
}

// Echter Editor: contenteditable=true + role=textbox, innerText = Verlauf.
function makeEditor(preText = PRE_TEXT) {
  const editorEl = {
    getAttribute: (a) => (a === 'contenteditable' ? 'true' : a === 'role' ? 'textbox' : null),
    tagName: 'DIV',
    innerText: preText,
    firstChild: {},
    focus: () => {}
  };
  return { _el: editorEl, evaluate: async (fn) => fn(editorEl) };
}

// Wrapper ohne contenteditable/role -> isRealComposeEditor false.
function makeFakeEditor() {
  const editorEl = {
    getAttribute: () => null,
    tagName: 'DIV',
    innerText: '',
    firstChild: null,
    focus: () => {}
  };
  return { _el: editorEl, evaluate: async (fn) => fn(editorEl) };
}

function makeBeforeSave() {
  const h = { _focus: 0, focus: async () => { h._focus++; } };
  return h;
}

// ---------------------------------------------------------------------------
// Fake-Page + Selektor-Routing
// ---------------------------------------------------------------------------
function makeReplyPage({ waitForSelector, dollar, doubleDollar, evaluate, url = 'https://outlook.office.com/mail/inbox' } = {}) {
  const page = {
    gotos: [], pressedKeys: [], _url: url, _loadStates: [],
    url: () => page._url,
    goto: async (u) => { page.gotos.push(u); },
    waitForTimeout: async () => {},
    waitForLoadState: async (s) => { page._loadStates.push(s); },
    waitForSelector: async (sel, o) => (waitForSelector ? waitForSelector(sel, o) : null),
    $: async (sel) => (dollar ? dollar(sel) : null),
    $$: async (sel) => (doubleDollar ? doubleDollar(sel) : []),
    evaluate: async (fn, ...args) => (evaluate ? evaluate(fn, ...args) : fn(...args)),
    keyboard: {
      press: async (k) => { page.pressedKeys.push(k); },
      type: async () => {},
      insertText: async () => {}
    }
  };
  return page;
}

const PANE_SEL_RE = /role="main"|Reading Pane|Lesebereich|ItemPartView/;
const ROW_SEL_RE = /data-convid|role="option"/;
const EDITOR_SEL_RE = /contenteditable="true"/;

function stdWaitRouter({ searchInput, rows, pane, editor }) {
  return async (sel) => {
    if (/topSearchInput|Search/i.test(sel)) return searchInput === undefined ? null : searchInput;
    if (ROW_SEL_RE.test(sel)) return rows === undefined ? null : rows;
    if (PANE_SEL_RE.test(sel)) return pane === undefined ? null : pane;
    if (EDITOR_SEL_RE.test(sel)) return editor === undefined ? null : editor;
    return null;
  };
}

function stdDollarRouter({ existingPane, beforeSave, inlineEditor }) {
  return async (sel) => {
    if (PANE_SEL_RE.test(sel)) return existingPane === undefined ? null : existingPane;
    if (EDITOR_SEL_RE.test(sel)) return beforeSave === undefined ? null : beforeSave;
    if (/Message body|Nachrichtentext/.test(sel)) return inlineEditor === undefined ? null : inlineEditor;
    return null;
  };
}

function stdDoubleDollar({ buttons = [], rows = [] }) {
  return async (sel) => {
    if (/button\[aria-label\]/.test(sel)) return buttons;
    if (ROW_SEL_RE.test(sel)) return rows;
    return [];
  };
}

// ---------------------------------------------------------------------------
// Client-Stubbing (Instanz-Methoden — kein Prototype-Leck)
// ---------------------------------------------------------------------------
function setupClient(page, over = {}) {
  const client = new OwaClient(over.realm || 'test-realm.invalid');
  const knobs = {
    getPageCalls: 0,
    navFolderCalls: [],
    populateCcCalls: [],
    extractRecipsCalls: 0,
    extractSourceCalls: 0,
    extractOwnCalls: 0,
    repairCcCalls: [],
    readPersistedCalls: 0,
    injectCalls: 0,
    verifyCalls: 0,
    lastVerifyOpts: null,
    inject: (p, ed, body) => ({ method: 'cdp-insertText', editorText: `${PRE_TEXT}\n${body}` }),
    verifyResults: [{ verified: true, detail: 'Text identisch', text: BODY, recipients: { to: [], cc: [] }, match: 'exact', diff: null }],
    composeRecips: { to: [], cc: [] },
    sourceRecipients: null,
    ownMailbox: null,
    repairResult: { repaired: false, reason: 'CC-Feld im Compose nicht gefunden' },
    recheckResult: { found: false, recipients: { to: [], cc: [] } },
    ...over
  };

  client.getPage = async () => { knobs.getPageCalls++; return page; };
  client.navigateFolder = async (f) => { knobs.navFolderCalls.push(f); };
  client._injectBodyText = async (p, ed, body) => { knobs.injectCalls++; return knobs.inject(p, ed, body); };
  client.verifyPersistedDraftBody = async (body, opts) => {
    const r = knobs.verifyResults[Math.min(knobs.verifyCalls, knobs.verifyResults.length - 1)];
    knobs.verifyCalls++;
    knobs.lastVerifyOpts = opts;
    return r;
  };
  client._populateComposeCc = async (p, cc) => { knobs.populateCcCalls.push(cc); };
  client._extractRecipientsFromCompose = async () => { knobs.extractRecipsCalls++; return knobs.composeRecips; };
  client._extractSourceRecipients = async () => { knobs.extractSourceCalls++; return knobs.sourceRecipients; };
  client._extractOwnMailboxAddress = async () => { knobs.extractOwnCalls++; return knobs.ownMailbox; };
  client._repairDraftCc = async (cc) => { knobs.repairCcCalls.push(cc); return knobs.repairResult; };
  client._readPersistedDraftRecipients = async () => { knobs.readPersistedCalls++; return knobs.recheckResult; };

  return { client, knobs };
}

// Standard-Flow-Grundlage: Zielmail per email_id, Reply-Button, echter Editor.
function flowSetup(over = {}) {
  const rowMatch = makeRow({ 'data-convid': 'cid-9' }, 'Heute 10:15\nChef Karl <chef@example.de>\nBetreff: Projekt-X');
  const pane = makePane(over.subject === undefined ? 'RE: Projekt-X' : over.subject);
  const editor = over.editor === undefined ? makeEditor() : over.editor;
  const beforeSave = makeBeforeSave();
  const replyBtn = makeButton({ 'aria-label': 'Antworten' }, 'Antworten');
  const buttons = over.buttons || [replyBtn];
  const rows = over.rows || [rowMatch];

  const page = makeReplyPage({
    waitForSelector: stdWaitRouter({ pane, editor, rows: rowMatch }),
    dollar: stdDollarRouter({ beforeSave, inlineEditor: over.inlineEditor }),
    doubleDollar: stdDoubleDollar({ buttons, rows })
  });
  const { client, knobs } = setupClient(page, over);
  return { client, knobs, page, rowMatch, pane, editor, beforeSave, replyBtn, buttons };
}

// ===========================================================================
describe('replyDraft — Validierung', () => {
  test('leer/whitespace/non-string body -> Throw VOR jedem Page-Zugriff', async () => {
    const f = flowSetup();
    for (const bad of [undefined, '', '   ', 42]) {
      await assert.rejects(() => f.client.replyDraft({ query: 'X', body: bad }), /body.*erforderlich.*nicht leer/i);
    }
    assert.equal(f.knobs.getPageCalls, 0);
  });
});

// ===========================================================================
describe('replyDraft — Ziellokalisation', () => {
  test('Suchpfad Happy: Zeilenwahl (neuestes Datum), Klick, Editor, Speichern, Verifikation', async () => {
    const rowDomNew = { getAttribute: (a) => (a === 'data-convid' ? 'cid-1' : a === 'id' ? 'r1' : null), innerText: 'Heute 10:15\nChef Karl <chef@example.de>\nBetreff: Projekt-X' };
    const rowDomOld = { getAttribute: (a) => (a === 'data-convid' ? 'cid-2' : null), innerText: 'Gestern 08:00\nAnderer <a@x.de>\nBetreff: Anders' };
    globalThis.document = { ...DEFAULT_DOC(), querySelectorAll: (sel) => (ROW_SEL_RE.test(sel) ? [rowDomNew, rowDomOld] : []) };

    const searchInput = makeSearchInput();
    const rowA = makeRow({ 'data-convid': 'cid-1' }, rowDomNew.innerText);
    const rowB = makeRow({ 'data-convid': 'cid-2' }, rowDomOld.innerText);
    const pane = makePane('RE: Projekt-X');
    const editor = makeEditor();
    const beforeSave = makeBeforeSave();
    const replyBtn = makeButton({ 'aria-label': 'Antworten' }, 'Antworten');
    const page = makeReplyPage({
      waitForSelector: stdWaitRouter({ searchInput, rows: rowA, pane, editor }),
      dollar: stdDollarRouter({ beforeSave }),
      doubleDollar: stdDoubleDollar({ buttons: [replyBtn], rows: [rowA, rowB] })
    });
    const { client, knobs } = setupClient(page);

    const res = await client.replyDraft({ query: 'Projekt', body: BODY });

    assert.equal(res.success, true);
    assert.equal(res.action, 'reply');
    assert.equal(res.subject, 'RE: Projekt-X');
    assert.match(res.targetMailPreview, /Chef Karl/);
    assert.equal(res.bodyInsertSource, 'cdp-insertText');
    assert.equal(res.persistedBodyVerified, true);
    assert.equal(res.signaturePresent, 'unverified', 'Realm ohne Signatur-Template -> ehrlich unverified');
    assert.equal(res.folder, 'Entwürfe (Drafts)');
    assert.match(res.message, /verifiziert/);
    // Such-Interaktion
    assert.deepEqual(searchInput.fills, ['']);
    assert.deepEqual(searchInput.typed, ['Projekt']);
    assert.ok(page.pressedKeys.includes('Enter'));
    assert.ok(page.pressedKeys.includes('Control+s'));
    assert.ok(page.gotos.length === 1 && /mail\/inbox/.test(page.gotos[0]));
    // Neueste Zeile wurde gewaehlt (Timestamp-Beweis, kein rows[0]-Guessen)
    assert.equal(rowA._clicked, true);
    assert.equal(rowB._clicked, false);
    assert.equal(replyBtn._clicked, true);
    assert.ok(beforeSave._focus >= 1, 'Fokus vor dem Speichern zurueck in den Editor');
    assert.equal(knobs.getPageCalls, 1);
  });

  test('Suchpfad: keine Zeilen -> ehrlicher Throw', async () => {
    const page = makeReplyPage({
      waitForSelector: stdWaitRouter({ searchInput: makeSearchInput() }),
      doubleDollar: stdDoubleDollar({ rows: [] })
    });
    const { client } = setupClient(page);
    await assert.rejects(
      () => client.replyDraft({ query: 'NichtDa', body: BODY }),
      /Keine E-Mail für Suchbegriff "NichtDa" gefunden/
    );
  });

  test('Suchpfad: kein parsebares Datum -> KEIN Blind-Klick (no-parsable-timestamp)', async () => {
    const rowDom = { getAttribute: (a) => (a === 'data-convid' ? 'cid-1' : null), innerText: 'Die Rechnung liegt bei, bitte pruefen' };
    globalThis.document = { ...DEFAULT_DOC(), querySelectorAll: (sel) => (ROW_SEL_RE.test(sel) ? [rowDom] : []) };
    const rowNoDate = makeRow({ 'data-convid': 'cid-1' }, rowDom.innerText);
    const page = makeReplyPage({
      waitForSelector: stdWaitRouter({ searchInput: makeSearchInput(), rows: rowNoDate }),
      doubleDollar: stdDoubleDollar({ rows: [rowNoDate] })
    });
    const { client, knobs } = setupClient(page);
    await assert.rejects(
      () => client.replyDraft({ query: 'Rechnung', body: BODY }),
      (e) => {
        assert.match(e.message, /keine nutzbare Zeile/);
        assert.match(e.message, /no-parsable-timestamp/);
        assert.match(e.message, /KEIN Entwurf erstellt/);
        return true;
      }
    );
    assert.equal(knobs.verifyCalls, 0, 'es wurde nichts gespeichert');
  });

  test('targetId-Pfad: Zeile per data-convid gefunden (URL bereits /mail)', async () => {
    const f = flowSetup();
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY });
    assert.equal(res.success, true);
    assert.equal(f.rowMatch._clicked, true);
    assert.deepEqual(f.knobs.navFolderCalls, [], 'URL enthaelt /mail -> kein Ordner-Wechsel');
  });

  test('targetId-Pfad: folder -> navigateFolder zuerst', async () => {
    const f = flowSetup();
    const res = await f.client.replyDraft({ email_id: 'cid-9', folder: 'sent', body: BODY });
    assert.equal(res.success, true);
    assert.deepEqual(f.knobs.navFolderCalls, ['sent']);
  });

  test('targetId-Pfad: ID nach 50 Scroll-Schleifen nicht gefunden -> Throw, kein Draft', async () => {
    const rowOther = makeRow({ 'data-convid': 'cid-andere' }, 'Falsche Mail');
    const f = flowSetup({ rows: [rowOther] });
    await assert.rejects(
      () => f.client.replyDraft({ email_id: 'cid-9', body: BODY }),
      /E-Mail mit ID "cid-9" konnte im Ordner nicht gefunden werden/
    );
    assert.equal(f.knobs.verifyCalls, 0);
    assert.equal(f.knobs.injectCalls, 0);
  });

  test('ohne id/query: Reading Pane offen -> erste Zeile wird NICHT geklickt', async () => {
    const rowFirst = makeRow({ 'data-convid': 'cid-first' }, 'Erste Mail');
    const f = flowSetup({ rows: [rowFirst] });
    f.page.$ = stdDollarRouter({ existingPane: f.pane, beforeSave: f.beforeSave });
    f.page.waitForSelector = stdWaitRouter({ pane: f.pane, editor: f.editor, rows: rowFirst });
    const res = await f.client.replyDraft({ body: BODY });
    assert.equal(res.success, true);
    assert.equal(rowFirst._clicked, false, 'Pane war offen -> kein Zoom auf die erste Zeile');
  });

  test('ohne id/query: kein Pane -> erste Zeile wird geklickt', async () => {
    const rowFirst = makeRow({ 'data-convid': 'cid-first' }, 'Erste Mail');
    const pane = makePane('RE: Projekt-X');
    const editor = makeEditor();
    const beforeSave = makeBeforeSave();
    const replyBtn = makeButton({ 'aria-label': 'Antworten' }, 'Antworten');
    const page = makeReplyPage({
      waitForSelector: stdWaitRouter({ pane, editor, rows: rowFirst }),
      dollar: stdDollarRouter({ existingPane: null, beforeSave }),
      doubleDollar: stdDoubleDollar({ buttons: [replyBtn], rows: [rowFirst] })
    });
    const { client, knobs } = setupClient(page);
    const res = await client.replyDraft({ body: BODY });
    assert.equal(res.success, true);
    assert.equal(rowFirst._clicked, true);
    assert.deepEqual(knobs.navFolderCalls, [], 'kein folder -> kein navigateFolder');
  });

  test('Lesebereich faellt aus -> Throw, kein Entwurf', async () => {
    const f = flowSetup({ rows: [] });
    f.page.$ = stdDollarRouter({ existingPane: null, beforeSave: f.beforeSave });
    f.page.waitForSelector = stdWaitRouter({ pane: null, editor: f.editor });
    await assert.rejects(
      () => f.client.replyDraft({ body: BODY }),
      /Lesebereich nach Öffnen der E-Mail nicht geladen/
    );
  });
});

// ===========================================================================
describe('replyDraft — REPLY-ZIEL-ASSERTION', () => {
  const rowDom = { getAttribute: (a) => (a === 'data-convid' ? 'cid-1' : null), innerText: 'Heute 10:15\nChef Karl <chef@example.de>\nBetreff: Projekt-X' };

  test('expected_from passt nicht -> Throw, KEIN Antwort-Entwurf', async () => {
    globalThis.document = { ...DEFAULT_DOC(), querySelectorAll: (sel) => (ROW_SEL_RE.test(sel) ? [rowDom] : []) };
    const rowA = makeRow({ 'data-convid': 'cid-1' }, rowDom.innerText);
    const page = makeReplyPage({
      waitForSelector: stdWaitRouter({ searchInput: makeSearchInput(), rows: rowA, pane: makePane('RE: Projekt-X'), editor: makeEditor() }),
      doubleDollar: stdDoubleDollar({ buttons: [makeButton({ 'aria-label': 'Antworten' }, 'Antworten')], rows: [rowA] })
    });
    const { client, knobs } = setupClient(page);
    // Andersdomain noetig: evidenceMatchesExpected matcht sonst ueber die
    // Domain 'example.de', die in der Quellmail zwar steckt, aber nicht die
    // erwartete Person bestaetigt.
    await assert.rejects(
      () => client.replyDraft({ query: 'Projekt', body: BODY, expected_from: 'fremd@anderswo.de' }),
      (e) => {
        assert.match(e.message, /REPLY-ZIEL-PRÜFUNG FEHLGESCHLAGEN \(expected_from\)/);
        assert.match(e.message, /KEIN Antwort-Entwurf erstellt/);
        return true;
      }
    );
    assert.equal(knobs.verifyCalls, 0);
  });

  test('expected_from + expected_subject passen -> Assertion im Return (Lesebereich-Chips zaehlen)', async () => {
    const rowA = makeRow({ 'data-convid': 'cid-1' }, rowDom.innerText);
    const chip = { getAttribute: (a) => (a === 'title' ? 'Chef Karl <chef@example.de>' : a === 'aria-label' ? 'Von Chef Karl' : null) };
    const paneFake = {
      innerText: 'Betreff: Projekt-X\nVon: Chef Karl',
      querySelectorAll: (sel) => (/\[title\], \[aria-label\]/.test(sel) ? [chip] : [])
    };
    globalThis.document = {
      ...DEFAULT_DOC(),
      querySelectorAll: (sel) => (ROW_SEL_RE.test(sel) ? [rowDom] : []),
      querySelector: (sel) => (PANE_SEL_RE.test(sel) ? paneFake : null)
    };
    const page = makeReplyPage({
      waitForSelector: stdWaitRouter({ searchInput: makeSearchInput(), rows: rowA, pane: makePane('RE: Projekt-X'), editor: makeEditor() }),
      doubleDollar: stdDoubleDollar({ buttons: [makeButton({ 'aria-label': 'Antworten' }, 'Antworten')], rows: [rowA] })
    });
    const { client } = setupClient(page);

    const res = await client.replyDraft({
      query: 'Projekt', body: BODY,
      expected_from: 'chef@example.de', expected_subject: 'Projekt-X'
    });

    assert.equal(res.success, true);
    assert.deepEqual(res.replyTargetAssertion, {
      checked: { subject: 'bestaetigt', from: 'bestaetigt' },
      unverified: []
    });
  });
});

// ===========================================================================
describe('replyDraft — Button-Suche', () => {
  test('kein Reply-Button (nur Weiterleiten) -> Throw', async () => {
    const fwd = makeButton({ 'aria-label': 'Weiterleiten' }, 'Weiterleiten');
    const f = flowSetup({ buttons: [fwd] });
    await assert.rejects(
      () => f.client.replyDraft({ email_id: 'cid-9', body: BODY }),
      /Button für "Antworten" in Outlook Web nicht gefunden/
    );
    assert.equal(f.knobs.verifyCalls, 0);
  });

  test('reply_all -> "Allen antworten"-Button waehlt replyDraft nicht "Antworten"', async () => {
    const replyBtn = makeButton({ 'aria-label': 'Antworten' }, 'Antworten');
    const replyAllBtn = makeButton({ 'aria-label': 'Allen antworten' }, 'Allen antworten');
    const source = {
      from: ['Chef Karl <chef@example.de>'],
      to: ['David Hallmann <ich@example.de>'],
      cc: ['Zeuge <zeuge@example.de>'],
      rolesSeen: { from: true, to: true, cc: true }
    };
    const f = flowSetup({
      buttons: [replyBtn, replyAllBtn],
      sourceRecipients: source,
      ownMailbox: 'ich@example.de',
      verifyResults: [{
        verified: true, detail: 'ok',
        text: BODY,
        recipients: { to: ['Chef Karl <chef@example.de>'], cc: ['Zeuge <zeuge@example.de>'] },
        match: 'exact', diff: null
      }]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY, reply_all: true });

    assert.equal(res.success, true);
    assert.equal(res.action, 'reply_all');
    assert.equal(res.replyAllRecipientsVerified, true);
    assert.equal(replyAllBtn._clicked, true);
    assert.equal(replyBtn._clicked, false, 'normales Antworten darf bei reply_all nicht klicken');
    assert.equal(f.knobs.extractSourceCalls, 1);
    assert.equal(f.knobs.extractOwnCalls, 1);
  });
});

// ===========================================================================
describe('replyDraft — Tab-Tracking', () => {
  test('Reply oeffnet neuen Tab -> activePage = neuer Tab, lastPage gesetzt', async () => {
    const f = flowSetup();
    const newTab = makeReplyPage({
      waitForSelector: stdWaitRouter({ editor: f.editor }),
      dollar: stdDollarRouter({ beforeSave: f.beforeSave })
    });
    const pagesArr = [f.page];
    f.replyBtn._onClick = () => { pagesArr.push(newTab); };
    // slice(): initialPages muss eine EIGENE Kopie sein — sonst waechst die
    // referenz-gleiche initialPages mit und der Längen-Vergleichim Loop
    // currentPages.length > initialPages.length trifft nie ein.
    browserManager.getContext = () => ({ pages: () => pagesArr.slice() });

    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY });

    assert.equal(res.success, true);
    assert.equal(f.client.getLastPage(), newTab);
    assert.ok(newTab._loadStates.includes('domcontentloaded'));
    assert.equal(f.knobs.verifyCalls, 1, 'Verifikation lief im neuen-Tab-Flow');
  });

  test('Inline-Editor ohne neuen Tab -> activePage bleibt Hauptpage', async () => {
    const inlineEditor = makeEditor();
    const f = flowSetup({ inlineEditor });
    browserManager.getContext = () => ({ pages: () => [f.page] });

    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY });

    assert.equal(res.success, true);
    assert.equal(f.client.getLastPage(), f.page);
  });
});

// ===========================================================================
describe('replyDraft — Editor-Huerden', () => {
  test('kein Editor gefunden -> Throw', async () => {
    const f = flowSetup({ editor: null });
    await assert.rejects(
      () => f.client.replyDraft({ email_id: 'cid-9', body: BODY }),
      /Compose-Editor für den Antwort-Entwurf konnte nicht gefunden werden/
    );
    assert.equal(f.knobs.injectCalls, 0);
  });

  test('Wrapper statt echtem Editor -> Abbruch (Textpruefung waere wertlos)', async () => {
    const f = flowSetup({ editor: makeFakeEditor() });
    await assert.rejects(
      () => f.client.replyDraft({ email_id: 'cid-9', body: BODY }),
      /kein echter Editor/
    );
    assert.equal(f.knobs.injectCalls, 0);
  });

  test('Caret nicht setzbar -> Throw, nichts gespeichert', async () => {
    globalThis.document = { ...DEFAULT_DOC(), createRange: () => { throw new Error('Range nicht verfuegbar'); } };
    const f = flowSetup();
    await assert.rejects(
      () => f.client.replyDraft({ email_id: 'cid-9', body: BODY }),
      /Cursor konnte nicht gesetzt werden/
    );
    assert.equal(f.knobs.injectCalls, 0, 'ohne Caret wird nicht getippt');
  });

  test('Injection scheitert (beide Wege) -> Throw mit Soll/Ist-Diagnose', async () => {
    const f = flowSetup({ inject: () => ({ method: null, editorText: '' }) });
    await assert.rejects(
      () => f.client.replyDraft({ email_id: 'cid-9', body: BODY }),
      (e) => {
        assert.match(e.message, /konnte NICHT in den Editor übernommen werden/);
        assert.match(e.message, /Soll\/Ist/);
        return true;
      }
    );
    assert.equal(f.knobs.verifyCalls, 0, 'nichts gespeichert');
  });

  test('Verlauf/Signatur durch Injection verloren -> ABBRUCH, kein Speichern', async () => {
    const f = flowSetup({ inject: () => ({ method: 'cdp-insertText', editorText: 'Nur der Antwort-Text' }) });
    await assert.rejects(
      () => f.client.replyDraft({ email_id: 'cid-9', body: BODY }),
      (e) => {
        assert.match(e.message, /ABBRUCH/);
        assert.match(e.message, /Verlauf bzw\. die Signatur verloren/);
        assert.match(e.message, /NICHT gespeichert/);
        return true;
      }
    );
    assert.equal(f.knobs.verifyCalls, 0);
  });
});

// ===========================================================================
describe('replyDraft — CC-Merge + persistierter CC-Nachweis', () => {
  test('CC im Compose + im persistierten Draft -> success, ccPersisted true', async () => {
    const f = flowSetup({
      composeRecips: { to: ['chef@example.de'], cc: ['cc@example.de'] },
      verifyResults: [{
        verified: true, detail: 'ok', text: BODY,
        recipients: { to: ['chef@example.de'], cc: ['cc@example.de'] },
        match: 'exact', diff: null
      }]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY, cc: 'cc@example.de' });

    assert.equal(res.success, true);
    assert.deepEqual(f.knobs.populateCcCalls, ['cc@example.de']);
    assert.equal(f.knobs.extractRecipsCalls, 1);
    assert.equal(res.ccMergedIntoCompose, true);
    assert.equal(res.ccRequested, 'cc@example.de');
    assert.equal(res.ccPersisted, true);
    assert.equal(res.ccLocation, 'cc');
    assert.match(res.message, /CC-Empfänger sind im gespeicherten Draft nachweisbar/);
    assert.deepEqual(f.knobs.lastVerifyOpts, { withRecipients: true });
  });

  test('CC fehlt im Draft, Reparatur scheitert -> success:false WARNUNG', async () => {
    const f = flowSetup({
      composeRecips: { to: [], cc: [] },
      verifyResults: [{ verified: true, detail: 'ok', text: BODY, recipients: { to: [], cc: [] }, match: 'exact', diff: null }],
      repairResult: { repaired: false, reason: 'CC-Feld nicht geoeffnet' }
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY, cc: 'cc@example.de' });

    assert.equal(res.success, false);
    assert.equal(res.ccPersisted, false);
    assert.equal(res.ccRepaired, false);
    assert.match(res.message, /WARNUNG/);
    assert.match(res.message, /NICHT als "Cc" nachweisbar/);
    assert.deepEqual(f.knobs.repairCcCalls, ['cc@example.de']);
    assert.equal(f.knobs.readPersistedCalls, 0, 'ohne erfolgreichen Repair kein Re-Read');
    assert.equal(res.folder, 'Entwürfe (Drafts)', 'Draft bleibt zur Sichtung liegen');
  });

  test('CC-Reparatur und Re-Read bestaetigen den persistierten Empfaenger', async () => {
    const f = flowSetup({
      composeRecips: { to: [], cc: [] },
      verifyResults: [{
        verified: true, detail: 'ok', text: BODY,
        recipients: { to: [], cc: [] }, match: 'exact', diff: null
      }],
      repairResult: { repaired: true },
      recheckResult: { found: true, recipients: { to: [], cc: ['cc@example.de'] } }
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY, cc: 'cc@example.de' });

    assert.equal(res.success, true);
    assert.equal(res.ccPersisted, true);
    assert.equal(res.ccRepaired, true);
    assert.deepEqual(f.knobs.repairCcCalls, ['cc@example.de']);
    assert.equal(f.knobs.readPersistedCalls, 1);
  });

  test('CC nur im To-Well wird als falsche Rolle gemeldet, nicht als fehlend', async () => {
    const f = flowSetup({
      composeRecips: { to: ['cc@example.de'], cc: [] },
      verifyResults: [{
        verified: true, detail: 'ok', text: BODY,
        recipients: { to: ['cc@example.de'], cc: [] }, match: 'exact', diff: null
      }]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY, cc: 'cc@example.de' });

    assert.equal(res.success, false);
    assert.equal(res.ccPersisted, false);
    assert.equal(res.ccLocation, 'to');
    assert.equal(f.knobs.repairCcCalls.length, 0);
  });
});

// ===========================================================================
describe('replyDraft — persistierter Nachweis + Signatur + Reply-All', () => {
  test('Draft nach dem Speichern nicht auffindbar -> success:false "unverified"', async () => {
    const f = flowSetup({
      verifyResults: [{ verified: null, detail: 'Draft nach dem Speichern nicht auffindbar', text: '', recipients: null, match: 'none', diff: null }]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY });

    assert.equal(res.success, false);
    assert.equal(res.persistedBodyVerified, 'unverified');
    assert.match(res.message, /NICHT nachweisbar/);
    assert.match(res.message, /Entwürfe/);
    assert.equal(res.folder, 'Entwürfe (Drafts)');
    assert.equal(f.knobs.verifyCalls, 1, 'Realm ohne Template -> kein Signatur-Re-Poll');
  });

  test('fuzzy persistierter Body bleibt erfolgreich und liefert Soll/Ist-Diff', async () => {
    const diff = { expectedLength: 38, actualLength: 39, firstExpectedLine: BODY, firstActualLine: `${BODY}!` };
    const f = flowSetup({
      verifyResults: [{
        verified: true, detail: 'mit Abweichung', text: `${BODY}!`, recipients: { to: [], cc: [] },
        match: 'fuzzy', diff
      }]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY });

    assert.equal(res.success, true);
    assert.equal(res.bodyMatch, 'fuzzy');
    assert.deepEqual(res.bodySollIst, diff);
    assert.match(res.message, /mit Abweichungen/);
  });

  test('Reply-All: Empfaenger nicht verifiziert -> success:false, Draft bleibt liegen', async () => {
    const source = {
      from: ['Chef Karl <chef@example.de>'],
      to: ['David Hallmann <ich@example.de>'],
      cc: ['Zeuge <zeuge@example.de>'],
      rolesSeen: { from: true, to: true, cc: true }
    };
    const f = flowSetup({
      buttons: [makeButton({ 'aria-label': 'Allen antworten' }, 'Allen antworten')],
      sourceRecipients: source,
      ownMailbox: 'ich@example.de',
      verifyResults: [{ verified: true, detail: 'ok', text: BODY, recipients: { to: [], cc: [] }, match: 'exact', diff: null }]
    });
    // reply_all: true — das Alias-Feld "replyAll" ist wegen des Default-Parameters
    // `reply_all = false` faktisch tot (false ?? replyAll === false).
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY, reply_all: true });

    assert.equal(res.success, false);
    assert.equal(res.action, 'reply_all');
    assert.equal(res.replyAllRecipientsVerified, false);
    assert.equal(res.persistedBodyVerified, true);
    assert.match(res.message, /Empfänger aber nicht verifiziert/);
    assert.match(res.message, /Quellrollen vollständig: true/);
    assert.equal(res.folder, 'Entwürfe (Drafts)');
  });

  test('d-velop-Signatur fehlt zuerst, Re-Poll findet sie -> success + signatureRepoll', async () => {
    const f = flowSetup({
      realm: 'd-velop.de',
      verifyResults: [
        { verified: true, detail: 'ok', text: 'Nur Antwort-Text ohne Signatur', recipients: { to: [], cc: [] }, match: 'exact', diff: null },
        { verified: true, detail: 'ok', text: 'Antwort-Text\n\nDavid.Hallmann@d-velop.de\nadesso SE', recipients: { to: [], cc: [] }, match: 'exact', diff: null }
      ]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY });

    assert.equal(res.success, true);
    assert.equal(res.signaturePresent, true);
    assert.equal(res.signatureRepoll, true);
    assert.equal(res.signatureRealm, 'd-velop.de');
    assert.equal(f.knobs.verifyCalls, 2, 'erster Read + ein Re-Poll');
  });

  test('d-velop-Signatur bleibt nach Re-Poll aus -> success:false ehrlich', async () => {
    const f = flowSetup({
      realm: 'd-velop.de',
      verifyResults: [
        { verified: true, detail: 'ok', text: 'Nur Antwort-Text', recipients: { to: [], cc: [] }, match: 'exact', diff: null },
        { verified: true, detail: 'ok', text: 'Immer noch ohne Signatur', recipients: { to: [], cc: [] }, match: 'exact', diff: null }
      ]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY });

    assert.equal(res.success, false);
    assert.equal(res.signaturePresent, false);
    assert.equal(res.signatureRepoll, false);
    assert.match(res.message, /Signatur des Realm 'd-velop\.de'[\s\S]*NICHT nachweisbar/);
    assert.equal(f.knobs.verifyCalls, 2);
    assert.equal(res.folder, 'Entwürfe (Drafts)');
  });
});
// ===========================================================================
// Branch-Luecke (Coverage 2027-01-01): Reply-Klick ohne neuen Tab UND ohne
// Inline-Editor -> die Warteschleife (5 s Budget) endet ohne Tab-Wechsel.
// Zeit wird per Date.now-Warp beschleunigt (kein echtes 5-s-Warten).
// ===========================================================================
describe('replyDraft — Tab-Wartezeit ohne Ergebnis', () => {
  test('kein neuer Tab und kein Inline-Editor -> Hauptpage bleibt aktiv (Budget abgelaufen)', async () => {
    const f = flowSetup();
    const pagesArr = [f.page];
    // Kein neuer Tab, kein Inline-Editor. Jeder Date.now-Aufruf schiebt die Uhr
    // um 2 s vor, damit die 5-s-Schleife nach wenigen Runden endet.
    const realNow = Date.now;
    let calls = 0;
    Date.now = () => { calls++; return realNow() + calls * 2000; };
    browserManager.getContext = () => ({ pages: () => pagesArr.slice() });
    try {
      const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY });
      assert.equal(f.client.getLastPage(), f.page, 'ohne Tab-Wechsel bleibt die Hauptpage');
      assert.equal(res.success, true);
    } finally {
      Date.now = realNow;
    }
  });
});

describe('replyDraft — persistierter Empfaengerzweig ohne Empfaengerdaten', () => {
  test('fehlgeschlagener Body-Nachweis ohne persistierte Empfaenger laesst recipients aus', async () => {
    const f = flowSetup({
      verifyResults: [{ verified: false, detail: 'Text nicht nachweisbar', text: '', recipients: null, match: 'none', diff: null }]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY });
    assert.equal(res.success, false);
    assert.equal(res.persistedBodyVerified, false);
    assert.equal(Object.hasOwn(res, 'recipients'), false);
    assert.equal(res.ccPersisted, undefined);
    assert.match(res.message, /Text nicht nachweisbar/);
  });

  test('CC-Reparatur kann nach erfolgreichem Klick keine Empfaenger erneut lesen', async () => {
    const f = flowSetup({
      verifyResults: [{ verified: true, detail: 'ok', text: BODY, recipients: null, match: 'exact', diff: null }],
      repairResult: { repaired: true },
      recheckResult: { found: false, recipients: { to: [], cc: [] } }
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY, cc: 'cc@example.de' });
    assert.equal(res.success, false);
    assert.equal(res.ccPersisted, false);
    assert.equal(res.ccRepaired, true);
    assert.deepEqual(res.recipients, { to: [], cc: [] });
    assert.equal(f.knobs.readPersistedCalls, 1);
  });

  test('fehlende Signatur bleibt ehrlich als false nach Re-Poll-Read ohne Text', async () => {
    const f = flowSetup({
      realm: 'd-velop.de',
      verifyResults: [
        { verified: true, detail: 'ok', text: 'Antwort ohne Signatur', recipients: { to: [], cc: [] }, match: 'exact', diff: null },
        { verified: true, detail: 'Editor fehlte', text: null, recipients: null, match: 'none', diff: null }
      ]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY });
    assert.equal(res.success, false);
    assert.equal(res.signaturePresent, false);
    assert.equal(res.signatureRepoll, false);
    assert.equal(res.persistedBodyVerified, true);
    assert.match(res.message, /Signatur des Realm 'd-velop\.de'/);
  });

  test('persistierter Reply-All mit exakten To/Cc-Rollen ist erfolgreich', async () => {
    const source = {
      from: ['Chef <chef@example.de>'],
      to: ['Kollegin <kollegin@example.de>'],
      cc: ['Beobachter <beobachter@example.de>'],
      rolesSeen: { from: true, to: true, cc: true }
    };
    const f = flowSetup({
      buttons: [makeButton({ 'aria-label': 'Allen antworten' }, 'Allen antworten')],
      sourceRecipients: source,
      ownMailbox: 'ich@example.de',
      verifyResults: [{
        verified: true,
        detail: 'ok',
        text: BODY,
        recipients: { to: ['chef@example.de', 'kollegin@example.de'], cc: ['beobachter@example.de'] },
        match: 'exact',
        diff: null
      }]
    });

    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY, reply_all: true });

    assert.equal(res.success, true);
    assert.equal(res.replyAllRecipientsVerified, true);
    assert.equal(res.action, 'reply_all');
  });
});

// ===========================================================================
// Cluster B (2027-01-02): Return-Kaskade der replyDraft-Alternativ-Zweige.
// Jeder eckige Klammer-Zweig (||, Ternary, bedingter Spread) braucht EINE
// execution mit jeweils andersartigem Fixture — sonst bleibt eine Seite
// branchnacht. Fixture-Variationen: langer Body (>200), leerer Pane-Subject,
// leere Zeilentexte (Preview leer), recipients null, reply_all, CC angefordert.
// ===========================================================================
const LONG_BODY = `Das ist ein bewusst langer Antwort-Text, der laenger als 200 Zeichen ist. `
  + `Er wird nur hier_used, um den preview-Kurzschluss (body.substring(0, 200) + '...') `
  + `in den Fehler-Returns und im Success-Return abzudecken. Ende.`;

describe('replyDraft — Return-Kaskade: alternative Branch-Zweige (Cluster B)', () => {
  const emptyRow = () => makeRow({ 'data-convid': 'cid-9' }, '');

  test('Body-Nachweis false bei reply_all + d-velop-Signatur false + CC + langem Body', async () => {
    // Deckt: action-Ternary (reply_all), subject/preview leer, preview-Triming,
    // persistedBodyVerified:false (nicht null), signaturePresent:false (nicht
    // null — d-velop-Template existiert), recipients present, ccRequested-Spread.
    const source = {
      from: ['Chef <chef@example.de>'], to: ['Ich <ich@example.de>'], cc: [],
      rolesSeen: { from: true, to: true, cc: true }
    };
    const f = flowSetup({
      realm: 'd-velop.de',
      subject: '',
      rows: [emptyRow()],
      buttons: [makeButton({ 'aria-label': 'Allen antworten' }, 'Allen antworten')],
      sourceRecipients: source,
      cc: 'cc@example.de',
      composeRecips: { to: [], cc: ['cc@example.de'] },
      verifyResults: [
        { verified: false, detail: 'Text weicht ab', text: 'Ohne Signatur', recipients: { to: ['chef@example.de'], cc: ['cc@example.de'] }, match: 'exact', diff: null },
        { verified: false, detail: 'Text weicht ab (repoll)', text: 'Ohne Signatur', recipients: { to: ['chef@example.de'], cc: ['cc@example.de'] }, match: 'exact', diff: null }
      ]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: LONG_BODY, reply_all: true, cc: 'cc@example.de' });

    assert.equal(res.success, false);
    assert.equal(res.action, 'reply_all');
    assert.equal(res.subject, undefined, 'leerer Pane-Subject -> undefined');
    assert.equal(res.targetMailPreview, undefined, 'leere Zeilentexte -> undefined');
    assert.equal(res.preview, LONG_BODY.slice(0, 200) + '...', 'langer Body wird getrimmt');
    assert.equal(res.persistedBodyVerified, false, 'false bleibt false (nicht "unverified")');
    assert.equal(res.signaturePresent, false, 'd-velop-Template -> false statt null');
    assert.deepEqual(res.recipients, { to: ['chef@example.de'], cc: ['cc@example.de'] });
    assert.equal(res.ccRequested, 'cc@example.de');
    assert.equal(res.ccPersisted, false);
  });

  test('Reply-All ohne Empfaenger-Beleg: langer Body, recipients null, leerer Subject', async () => {
    const source = {
      from: ['Chef Karl <chef@example.de>'], to: ['David Hallmann <ich@example.de>'], cc: ['Zeuge <zeuge@example.de>'],
      rolesSeen: { from: true, to: true, cc: true }
    };
    const f = flowSetup({
      subject: '',
      rows: [emptyRow()],
      buttons: [makeButton({ 'aria-label': 'Allen antworten' }, 'Allen antworten')],
      sourceRecipients: source,
      ownMailbox: 'ich@example.de',
      verifyResults: [{ verified: true, detail: 'ok', text: BODY, recipients: null, match: 'exact', diff: null }]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: LONG_BODY, reply_all: true });

    assert.equal(res.success, false);
    assert.equal(res.replyAllRecipientsVerified, false);
    assert.equal(res.subject, undefined);
    assert.equal(res.targetMailPreview, undefined);
    assert.equal(res.preview, LONG_BODY.slice(0, 200) + '...');
    assert.equal(Object.hasOwn(res, 'recipients'), false, 'recipients null -> kein Feld');
  });

  test('Signatur fehlt (einfach) + CC + langer Body + leere Meta-Felder', async () => {
    const f = flowSetup({
      realm: 'd-velop.de',
      subject: '',
      rows: [emptyRow()],
      cc: 'cc@example.de',
      composeRecips: { to: [], cc: ['cc@example.de'] },
      verifyResults: [
        { verified: true, detail: 'ok', text: 'Ohne Signatur', recipients: { to: [], cc: ['cc@example.de'] }, match: 'exact', diff: null },
        { verified: true, detail: 'ok', text: 'Immer noch ohne Signatur', recipients: { to: [], cc: ['cc@example.de'] }, match: 'exact', diff: null }
      ]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: LONG_BODY, cc: 'cc@example.de' });

    assert.equal(res.success, false);
    assert.equal(res.signaturePresent, false);
    assert.equal(res.action, 'reply');
    assert.equal(res.subject, undefined);
    assert.equal(res.targetMailPreview, undefined);
    assert.equal(res.preview, LONG_BODY.slice(0, 200) + '...');
    assert.equal(res.ccRequested, 'cc@example.de', 'ccState-Spread im Signatur-Fehler-Return');
    assert.equal(res.ccPersisted, true);
  });

  test('Signatur fehlt ohne persistierte Empfaenger -> recipients-Feld fehlt', async () => {
    const f = flowSetup({
      realm: 'd-velop.de',
      verifyResults: [
        { verified: true, detail: 'ok', text: 'Ohne Signatur', recipients: null, match: 'exact', diff: null },
        { verified: true, detail: 'ok', text: 'Immer noch ohne Signatur', recipients: null, match: 'exact', diff: null }
      ]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY });

    assert.equal(res.success, false);
    assert.equal(res.signaturePresent, false);
    assert.equal(Object.hasOwn(res, 'recipients'), false);
  });

  test('Signatur fehlt bei verifiziertem Reply-All -> action reply_all', async () => {
    const source = {
      from: ['Chef <chef@example.de>'], to: ['Kollegin <kollegin@example.de>'], cc: ['Beobachter <beobachter@example.de>'],
      rolesSeen: { from: true, to: true, cc: true }
    };
    const f = flowSetup({
      realm: 'd-velop.de',
      buttons: [makeButton({ 'aria-label': 'Allen antworten' }, 'Allen antworten')],
      sourceRecipients: source,
      ownMailbox: 'ich@example.de',
      cc: 'cc@example.de',
      composeRecips: { to: [], cc: ['cc@example.de'] },
      verifyResults: [
        { verified: true, detail: 'ok', text: 'Ohne Signatur', recipients: { to: ['chef@example.de', 'kollegin@example.de'], cc: ['beobachter@example.de', 'cc@example.de'] }, match: 'exact', diff: null },
        { verified: true, detail: 'ok', text: 'Immer noch ohne Signatur', recipients: { to: ['chef@example.de', 'kollegin@example.de'], cc: ['beobachter@example.de', 'cc@example.de'] }, match: 'exact', diff: null }
      ]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: BODY, reply_all: true, cc: 'cc@example.de' });

    assert.equal(res.success, false);
    assert.equal(res.action, 'reply_all');
    assert.equal(res.signaturePresent, false);
    assert.equal(res.replyAllRecipientsVerified, undefined, 'Signatur-Return kommt vor dem Empfaenger-Check nicht mehr');
  });

  // NOTE: reply_all + angefordertes CC, das im Draft fehlt, ist UNERREICHBAR:
  // buildReplyAllRecipientExpectation merged requestedCc in expected.cc (Zeile
  // ~10302), daher scheitert ccVerified im Reply-All-Check IMMER zuerst — der
  // CC-Fehlt-Return (~10764) erreicht reply_all nie. Der Return wird hier ueber
  // den einfachen Reply mit langer Body + leeren Meta-Feldern abgedeckt
  // (Gegenseite zu 'CC fehlt im Draft, Reparatur scheitert' mit kurzem Body).
  test('CC fehlt im Draft bei einfachem Reply + langem Body + leeren Meta-Feldern', async () => {
    const f = flowSetup({
      subject: '',
      rows: [emptyRow()],
      cc: 'cc@example.de',
      composeRecips: { to: [], cc: [] },
      repairResult: { repaired: false, reason: 'CC-Feld nicht geoeffnet' },
      verifyResults: [{
        verified: true, detail: 'ok', text: BODY,
        recipients: { to: ['chef@example.de'], cc: [] },
        match: 'exact', diff: null
      }]
    });
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: LONG_BODY, cc: 'cc@example.de' });

    assert.equal(res.success, false);
    assert.equal(res.ccPersisted, false);
    assert.equal(res.action, 'reply');
    assert.equal(res.subject, undefined);
    assert.equal(res.targetMailPreview, undefined);
    assert.equal(res.preview, LONG_BODY.slice(0, 200) + '...');
    assert.equal(res.ccMergedIntoCompose, false);
    assert.equal(res.ccRequested, 'cc@example.de');
  });

  test('Success-Return mit leerem Realm, leerem Subject und langem Body', async () => {
    const f = flowSetup({ subject: '' });
    f.client.realm = ''; // Pfad OHNE Realm-Template: Signatur 'unverified'
    const res = await f.client.replyDraft({ email_id: 'cid-9', body: LONG_BODY });

    assert.equal(res.success, true);
    assert.equal(res.subject, undefined);
    assert.equal(res.preview, LONG_BODY.slice(0, 200) + '...');
    assert.equal(res.signaturePresent, 'unverified');
    assert.equal(res.signatureRealm, undefined, 'Realm leer -> undefined statt ""');
  });
});
