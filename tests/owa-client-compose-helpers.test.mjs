import { test, describe, beforeEach, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import { OwaClient } from '../src/owa.js';

// Batch 6 der Outlook-Coverage-Kampagne: Compose-Helfer
// (verifyPersistedDraftBody, _extractRecipientsFromCompose,
// _extractOwnMailboxAddress, _extractSourceRecipients,
// _readPersistedDraftRecipients, _populateComposeCc, _repairDraftCc).
//
// Die evaluate-Callbacks der Produktion laufen gegen globale document/window-
// Fakes (Default in beforeEach, Ueberschreibungen pro Test). Die echten
// Echtzeit-Waits in verifyPersistedDraftBody (3s + 3.5s) werden per
// setTimeout-Patch auf 0 verzogen (withFastTimers, sauber zurueckgesetzt).

const EXPECTED = 'Alles klar, ichuemme mir das bis Mittag.';

// ---------------------------------------------------------------------------
// Globale DOM-Fakes + Restore
// ---------------------------------------------------------------------------
const DEFAULT_DOC = () => ({
  querySelectorAll: () => [],
  querySelector: () => null,
  activeElement: null,
  createRange: () => ({ setStart() {}, collapse() {}, selectNodeContents() {} }),
  body: { innerText: '' }
});
const DEFAULT_WIN = () => ({
  getSelection: () => ({ removeAllRanges() {}, addRange() {} })
});

let prevDoc, prevWin;
beforeEach(() => {
  prevDoc = globalThis.document;
  prevWin = globalThis.window;
  globalThis.document = DEFAULT_DOC();
  globalThis.window = DEFAULT_WIN();
});
afterEach(() => {
  if (prevDoc === undefined) delete globalThis.document; else globalThis.document = prevDoc;
  if (prevWin === undefined) delete globalThis.window; else globalThis.window = prevWin;
});

// Echtzeit-Waits (setTimeout) auf 0 verzogen — fuer verifyPersistedDraftBody.
function withFastTimers(fn) {
  const realST = globalThis.setTimeout;
  globalThis.setTimeout = (cb, ms, ...args) => realST(cb, 0, ...args);
  const result = (async () => fn())();
  return result.finally(() => { globalThis.setTimeout = realST; });
}

// ---------------------------------------------------------------------------
// Fake-Page fuer die Helfer
// ---------------------------------------------------------------------------
function makeHelperPage({ dollar, evaluate, evaluateHandle, waitForSelector, keyboard, mouse } = {}) {
  const page = {
    _url: 'https://outlook.office.com/mail/drafts',
    url: () => page._url,
    goto: async () => {},
    waitForTimeout: async () => {},
    waitForSelector: async (sel, o) => (waitForSelector ? waitForSelector(sel, o) : null),
    $: async (sel) => (dollar ? dollar(sel) : null),
    evaluate: async (fn, ...args) => (evaluate ? evaluate(fn, ...args) : fn(...args)),
    evaluateHandle: async (fn, ...args) => (evaluateHandle ? evaluateHandle(fn, ...args) : { asElement: async () => null }),
    keyboard: keyboard || { press: async () => {}, type: async () => {}, insertText: async () => {} },
    mouse: mouse || { click: async () => {} }
  };
  return page;
}

function setupClient(over = {}) {
  const client = new OwaClient('test-realm.invalid');
  const knobs = {
    navFolderCalls: [],
    getPageCalls: 0,
    extractCalls: 0,
    populateCalls: [],
    ...over
  };
  // over.real: Namen von Methoden, die der Test ECHT aufrufen will
  // (z. B. _extractRecipientsFromCompose selbst) — alles andere wird gestubbt.
  const real = new Set(over.real || []);

  if (!real.has('navigateFolder')) client.navigateFolder = async (f) => { knobs.navFolderCalls.push(f); if (knobs.navFolderThrows) throw new Error(knobs.navFolderThrows); };
  if (!real.has('getPage')) client.getPage = async () => { knobs.getPageCalls++; return knobs.page; };
  if (!real.has('_extractRecipientsFromCompose')) client._extractRecipientsFromCompose = async () => { knobs.extractCalls++; return knobs.extractResult || { to: [], cc: [] }; };
  if (!real.has('_extractOwnMailboxAddress')) client._extractOwnMailboxAddress = async () => { if (knobs.ownThrows) throw new Error('own kaputt'); return knobs.ownResult !== undefined ? knobs.ownResult : null; };
  if (!real.has('_populateComposeCc')) client._populateComposeCc = async (p, cc) => { knobs.populateCalls.push({ p, cc }); if (knobs.populateThrows) throw new Error(knobs.populateThrows); return knobs.populateResult; };
  return { client, knobs };
}

// ===========================================================================
describe('verifyPersistedDraftBody', () => {
  test('kein [Draft] in der Liste -> verified null, Editor wird nicht gelesen', async () => {
    let editorQueries = 0;
    globalThis.document = {
      ...DEFAULT_DOC(),
      querySelectorAll: (sel) => (/data-convid/.test(sel)
        ? [{ innerText: 'RE: Alte Mail (kein Draft)', getAttribute: () => 'cid-alt', click() {} }]
        : []),
      querySelector: (sel) => { editorQueries++; return null; }
    };
    const page = makeHelperPage();
    const { client, knobs } = setupClient({ page });
    await withFastTimers(async () => {
      const res = await client.verifyPersistedDraftBody(EXPECTED);
      assert.equal(res.verified, null);
      assert.match(res.detail, /nicht in der Entwurfsliste auffindbar/);
      assert.deepEqual(knobs.navFolderCalls, ['drafts']);
      assert.equal(editorQueries, 0, 'ohne Draft-ID wird der Editor ueberhaupt nicht gelesen');
    });
  });

  test('exact match + withRecipients -> verified true, recipient-Mitschnitt', async () => {
    const draftRow = { innerText: 'RE: Projekt-X [Draft]', getAttribute: (a) => (a === 'data-convid' ? 'cid-d1' : null), _clicked: false, click() { draftRow._clicked = true; } };
    globalThis.document = {
      ...DEFAULT_DOC(),
      querySelectorAll: (sel) => (/data-convid/.test(sel) ? [draftRow] : []),
      querySelector: (sel) => (/contenteditable="true"/.test(sel) ? { innerText: EXPECTED } : null)
    };
    const page = makeHelperPage();
    const { client } = setupClient({ page, extractResult: { to: ['chef@example.de'], cc: [] } });
    await withFastTimers(async () => {
      const res = await client.verifyPersistedDraftBody(EXPECTED, { withRecipients: true });
      assert.equal(res.verified, true);
      assert.equal(res.match, 'exact');
      assert.equal(res.text, EXPECTED);
      assert.deepEqual(res.recipients, { to: ['chef@example.de'], cc: [] });
      assert.match(res.detail, /Match: exact/);
      assert.equal(draftRow._clicked, true, 'oberster [Draft] wurde geoeffnet');
    });
  });

  test('Pane-Fallback (kein Editor-Knoten) -> Text zaehlt, Editor gefunden: false', async () => {
    globalThis.document = {
      ...DEFAULT_DOC(),
      querySelectorAll: (sel) => (/data-convid/.test(sel)
        ? [{ innerText: 'Draft [Draft]', getAttribute: () => 'cid-d2', click() {} }]
        : []),
      querySelector: (sel) => (/role="main"/.test(sel) ? { innerText: EXPECTED } : null)
    };
    const page = makeHelperPage();
    const { client } = setupClient({ page });
    await withFastTimers(async () => {
      const res = await client.verifyPersistedDraftBody(EXPECTED);
      assert.equal(res.verified, true);
      assert.equal(res.match, 'exact');
      assert.match(res.detail, /Editor gefunden: false/);
    });
  });

  test('fuzzy match (nur Gross/Kleinschreibung) -> verified true + diff gemeldet', async () => {
    globalThis.document = {
      ...DEFAULT_DOC(),
      querySelectorAll: (sel) => (/data-convid/.test(sel)
        ? [{ innerText: 'Draft [Draft]', getAttribute: () => 'cid-d3', click() {} }]
        : []),
      querySelector: (sel) => (/contenteditable="true"/.test(sel)
        ? { innerText: 'ALLES KLAR, ICHUEMME MIR DAS BIS MITTAG.' }
        : null)
    };
    const page = makeHelperPage();
    const { client } = setupClient({ page });
    await withFastTimers(async () => {
      const res = await client.verifyPersistedDraftBody(EXPECTED);
      assert.equal(res.verified, true);
      assert.equal(res.match, 'fuzzy');
      assert.ok(res.diff, 'Abweichung muss als diff mitgeteilt werden');
    });
  });

  test('komplett abweichender Text -> verified false, match none', async () => {
    globalThis.document = {
      ...DEFAULT_DOC(),
      querySelectorAll: (sel) => (/data-convid/.test(sel)
        ? [{ innerText: 'Draft [Draft]', getAttribute: () => 'cid-d4', click() {} }]
        : []),
      querySelector: (sel) => (/contenteditable="true"/.test(sel)
        ? { innerText: 'Voellig anderer Inhalt ohne Verbindung zum Auftrag.' }
        : null)
    };
    const page = makeHelperPage();
    const { client } = setupClient({ page });
    await withFastTimers(async () => {
      const res = await client.verifyPersistedDraftBody(EXPECTED);
      assert.equal(res.verified, false);
      assert.equal(res.match, 'none');
    });
  });

  test('navigateFolder wirft -> Nachweis nicht durchfuehrbar (kein Crash)', async () => {
    const { client } = setupClient({ navFolderThrows: 'Ordner nicht erreicht' });
    const res = await client.verifyPersistedDraftBody(EXPECTED);
    assert.equal(res.verified, null);
    assert.match(res.detail, /Nachweis nicht durchfuehrbar/);
  });
});

// ===========================================================================
describe('_extractRecipientsFromCompose', () => {
  test('Chips (to/cc/qcY7b) + Input-Werte, Listenzeilenuebersprung, Status-Praefix', async () => {
    const wellTo = { getAttribute: (a) => (a === 'aria-label' ? 'An: 2' : null), parentElement: null };
    const wellCc = { getAttribute: (a) => (a === 'aria-label' ? 'Cc: 1' : null), parentElement: null };
    const chips = [
      { getAttribute: (a) => (a === 'title' ? 'Chef Karl <chef@example.de>' : null), parentElement: wellTo, closest: () => null, innerText: '' },
      { getAttribute: (a) => (a === 'aria-label' ? 'Zeuge <zeuge@example.de>' : null), parentElement: wellCc, closest: () => null, innerText: '' },
      { getAttribute: () => null, classList: { contains: (c) => c === 'qcY7b' }, parentElement: null, closest: () => null, innerText: 'qc@example.de' },
      { getAttribute: () => null, closest: () => ({}), innerText: 'list@example.de' },
      { getAttribute: (a) => (a === 'title' ? 'Away tom@x.de' : null), parentElement: wellTo, closest: () => null, innerText: '' }
    ];
    const inputs = [
      { getAttribute: (a) => (a === 'aria-label' ? 'An' : null), value: 'fresh-to@example.de' },
      { getAttribute: (a) => (a === 'aria-label' ? 'Cc' : null), value: 'fresh-cc@example.de' },
      { getAttribute: (a) => (a === 'aria-label' ? 'Cc' : null), value: '   ' }
    ];
    globalThis.document = {
      ...DEFAULT_DOC(),
      querySelectorAll: (sel) => {
        if (/input\[aria-label\]/.test(sel)) return inputs;
        if (/_EType_RECIPIENT_ENTITY|validPill|title\*="@"|aria-label\*="@" /.test(sel) || /title\*="@"\], \[aria-label\*="@"/.test(sel)) return chips;
        return [];
      }
    };
    const page = makeHelperPage();
    const { client } = setupClient({ real: ['_extractRecipientsFromCompose'], ownResult: 'ich@example.de' });

    const res = await client._extractRecipientsFromCompose(page);

    assert.deepEqual(res.to, ['Chef Karl <chef@example.de>', 'tom@x.de', 'fresh-to@example.de']);
    assert.deepEqual(res.cc, ['Zeuge <zeuge@example.de>', 'qc@example.de', 'fresh-cc@example.de']);
  });

  test('evaluate wirft -> leere Wells (Best-Effort)', async () => {
    const page = makeHelperPage({ evaluate: () => { throw new Error('DOM explodiert'); } });
    const { client } = setupClient({ real: ['_extractRecipientsFromCompose'] });
    const res = await client._extractRecipientsFromCompose(page);
    assert.deepEqual(res, { to: [], cc: [] });
  });

  test('Own-Mailbox-Abruf scheitert -> Wells kommen trotzdem zurueck', async () => {
    globalThis.document = {
      ...DEFAULT_DOC(),
      querySelectorAll: (sel) => {
        if (/input\[aria-label\]/.test(sel)) return [];
        if (/title\*="@"\], \[aria-label\*="@"/.test(sel)) {
          return [{ getAttribute: (a) => (a === 'title' ? 'Chef <chef@example.de>' : null), parentElement: { getAttribute: (a) => (a === 'aria-label' ? 'An' : null), parentElement: null }, closest: () => null, innerText: '' }];
        }
        return [];
      }
    };
    const page = makeHelperPage();
    const { client } = setupClient({ real: ['_extractRecipientsFromCompose'], ownThrows: true });
    const res = await client._extractRecipientsFromCompose(page);
    assert.deepEqual(res.to, ['Chef <chef@example.de>']);
    assert.deepEqual(res.cc, []);
  });
});

// ===========================================================================
describe('_extractOwnMailboxAddress', () => {
  test('Account-Element mit Adresse -> erste E-Mail-Gewinnung', async () => {
    globalThis.document = {
      ...DEFAULT_DOC(),
      querySelector: (sel) => (/data-tid="account"/.test(sel)
        ? { getAttribute: (a) => (a === 'aria-label' ? 'David Hallmann (ich@example.de)' : null), innerText: 'David Hallmann' }
        : null)
    };
    const page = makeHelperPage();
    const { client } = setupClient({ real: ['_extractOwnMailboxAddress'], page });
    const res = await client._extractOwnMailboxAddress(page);
    assert.equal(res, 'ich@example.de');
  });

  test('kein Account-Element -> null', async () => {
    const page = makeHelperPage();
    const { client } = setupClient({ real: ['_extractOwnMailboxAddress'], page });
    const res = await client._extractOwnMailboxAddress(page);
    assert.equal(res, null);
  });
});

// ===========================================================================
describe('_extractSourceRecipients', () => {
  const chip = (label, wellEl) => ({
    getAttribute: (a) => (a === 'title' ? label : null),
    parentElement: wellEl,
    innerText: ''
  });
  const well = (aria) => ({ getAttribute: (a) => (a === 'aria-label' ? aria : null), parentElement: null });

  test('Von/An/Cc-Chips werden den Rollen zugeordnet, unbekannte Wells uebersprungen', async () => {
    const pane = {
      querySelectorAll: (sel) => [
        chip('Chef Karl <chef@example.de>', well('Von')),
        chip('Ich <ich@example.de>', well('An')),
        chip('Zeuge <zeuge@example.de>', well('Kopie')),
        chip('Unbekannt <u@x.de>', null)
      ]
    };
    globalThis.document = { ...DEFAULT_DOC(), querySelector: (sel) => (/role="main"/.test(sel) ? pane : null) };
    const page = makeHelperPage();
    const { client } = setupClient({ page });

    const res = await client._extractSourceRecipients(page);

    assert.deepEqual(res.from, ['Chef Karl <chef@example.de>']);
    assert.deepEqual(res.to, ['Ich <ich@example.de>']);
    assert.deepEqual(res.cc, ['Zeuge <zeuge@example.de>']);
    assert.deepEqual(res.rolesSeen, { from: true, to: true, cc: true });
  });

  test('kein Lesebereich -> null', async () => {
    const page = makeHelperPage();
    const { client } = setupClient({ page });
    const res = await client._extractSourceRecipients(page);
    assert.equal(res, null);
  });
});

// ===========================================================================
describe('_readPersistedDraftRecipients', () => {
  test('Draft geoeffnet -> found true + recipient-Mitschnitt', async () => {
    const draftRow = { innerText: 'RE: X [Draft]', _clicked: false, click() { draftRow._clicked = true; } };
    globalThis.document = { ...DEFAULT_DOC(), querySelectorAll: (sel) => (/data-convid/.test(sel) ? [draftRow] : []) };
    const page = makeHelperPage();
    const { client, knobs } = setupClient({ page, extractResult: { to: [], cc: ['cc@example.de'] } });

    const res = await client._readPersistedDraftRecipients();

    assert.equal(res.found, true);
    assert.deepEqual(res.recipients, { to: [], cc: ['cc@example.de'] });
    assert.equal(knobs.extractCalls, 1);
    assert.equal(draftRow._clicked, true);
    assert.deepEqual(knobs.navFolderCalls, ['drafts']);
  });

  test('kein [Draft] -> found false, Extraktion nicht ausgelöst', async () => {
    globalThis.document = { ...DEFAULT_DOC(), querySelectorAll: () => [] };
    const page = makeHelperPage();
    const { client, knobs } = setupClient({ page });

    const res = await client._readPersistedDraftRecipients();

    assert.equal(res.found, false);
    assert.deepEqual(res.recipients, { to: [], cc: [] });
    assert.equal(knobs.extractCalls, 0);
  });

  test('navigateFolder wirft -> found false (Best-Effort)', async () => {
    const { client } = setupClient({ navFolderThrows: 'Ordner fort' });
    const res = await client._readPersistedDraftRecipients();
    assert.equal(res.found, false);
    assert.deepEqual(res.recipients, { to: [], cc: [] });
  });
});

// ===========================================================================
describe('_populateComposeCc', () => {
  // CC-Eingabefeld-Handling: page.$ routing — Button-Selektoren zuerst,
  // dann Input/Div-Kandidaten, dann Suggestion/Option-Handles.
  function ccPage({ ccInput, ccButton, optionHandle, boundingBox, activeAria = 'Cc', typeThrows } = {}) {
    const typed = [];
    const pressed = [];
    const mouseClicks = [];
    const dollar = async (sel) => {
      if (/button\[.*(?:Cc|Kopie)/i.test(sel) || /button\[title\*="(?:Cc|Kopie)/i.test(sel)) return ccButton || null;
      if (/aria-label\*?="(?:Cc|Kopie)/i.test(sel)) return ccInput || null;
      if (/FloatingSuggestions|role="option"/.test(sel)) return optionHandle || null;
      return null;
    };
    const keyboard = {
      press: async (k) => { pressed.push(k); },
      type: async (t) => { if (typeThrows) throw new Error(typeThrows); typed.push(t); },
      insertText: async () => {}
    };
    const mouse = { click: async (x, y) => { mouseClicks.push({ x, y }); } };
    const page = makeHelperPage({
      dollar,
      keyboard,
      mouse,
      waitForSelector: async (sel) => (ccInput && /aria-label\*?="(?:Cc|Kopie)/i.test(sel) ? ccInput : null)
    });
    return { page, typed, pressed, mouseClicks };
  }

  test('Happy-Pfad multi-Part: Fokus, Mouse-Klick ins Feld, Tippen, Enter', async () => {
    const ccInput = {
      _clicks: 0, _scrolled: 0, isContentEditable: false,
      click: async () => { ccInput._clicks++; }, isVisible: async () => true,
      scrollIntoViewIfNeeded: async () => { ccInput._scrolled++; },
      boundingBox: async () => ({ x: 10, y: 20, width: 100, height: 30 }),
      focus: () => {}
    };
    globalThis.document = { ...DEFAULT_DOC(), activeElement: { getAttribute: (a) => (a === 'aria-label' ? 'Cc' : null) } };
    const { page, typed, pressed, mouseClicks } = ccPage({ ccInput });
    const { client } = setupClient({ real: ['_populateComposeCc'], page });

    const res = await client._populateComposeCc(page, 'cc@example.de; b@y.de');

    assert.equal(res, undefined, 'Erfolgspfad hat keinen expliziten Return');
    assert.deepEqual(typed, ['cc@example.de', 'b@y.de']);
    assert.deepEqual(pressed, ['Enter', 'Enter']);
    assert.equal(mouseClicks.length, 2, 'pro Adresse ein Mouse-Klick in die Feldmitte');
    assert.deepEqual(mouseClicks[0], { x: 10 + Math.min(24, 50), y: 35 });
    assert.equal(ccInput._scrolled, 2);
    assert.ok(ccInput._clicks >= 1, 'CC-Feld wurde vor dem Tippen geklickt');
  });

  test('kein CC-Feld und kein CC-Button -> Guard: false, es wird nie getippt', async () => {
    const typed = [];
    const page = makeHelperPage({
      dollar: async () => null,
      evaluateHandle: async () => ({ asElement: async () => null }),
      keyboard: { press: async () => {}, type: async (t) => { typed.push(t); }, insertText: async () => {} }
    });
    const { client } = setupClient({ real: ['_populateComposeCc'], page });

    const res = await client._populateComposeCc(page, 'cc@example.de');

    assert.equal(res, false, 'ohne echtes CC-Eingabefeld darf NICHT getippt werden (sonst laeuft CC in den Body)');
    assert.deepEqual(typed, []);
  });

  test('Fokus haengt im Body-Editor -> Guard: false', async () => {
    const typed = [];
    globalThis.document = { ...DEFAULT_DOC(), activeElement: { getAttribute: (a) => (a === 'aria-label' ? 'Message body' : null) } };
    const ccInput = { click: async () => {}, isVisible: async () => true, scrollIntoViewIfNeeded: async () => {}, boundingBox: async () => ({ x: 0, y: 0, width: 50, height: 20 }), focus: () => {} };
    const { page } = ccPage({ ccInput, typeThrows: null });
    page.keyboard.type = async (t) => { typed.push(t); };
    const { client } = setupClient({ real: ['_populateComposeCc'], page });

    const res = await client._populateComposeCc(page, 'cc@example.de');

    assert.equal(res, false, 'CC darf nie in den Body tippen');
    assert.deepEqual(typed, []);
  });

  test('Suggestion offen nach Enter -> Escape schliesst sie', async () => {
    const ccInput = { click: async () => {}, isVisible: async () => true, scrollIntoViewIfNeeded: async () => {}, boundingBox: async () => ({ x: 0, y: 0, width: 50, height: 20 }), focus: () => {} };
    const optionHandle = { _tag: 'suggestion' };
    globalThis.document = { ...DEFAULT_DOC(), activeElement: { getAttribute: (a) => (a === 'aria-label' ? 'Cc' : null) } };
    const { page, pressed } = ccPage({ ccInput, optionHandle });
    const { client } = setupClient({ real: ['_populateComposeCc'], page });

    await client._populateComposeCc(page, 'cc@example.de');

    assert.deepEqual(pressed, ['Enter', 'Escape']);
  });

  test('boundingBox null -> Fallback auf force-click ins Feld', async () => {
    let clicks = 0;
    const ccInput = { click: async () => { clicks++; }, isVisible: async () => true, scrollIntoViewIfNeeded: async () => {}, boundingBox: async () => null, focus: () => {} };
    globalThis.document = { ...DEFAULT_DOC(), activeElement: { getAttribute: (a) => (a === 'aria-label' ? 'Cc' : null) } };
    const { page, mouseClicks } = ccPage({ ccInput });
    const { client } = setupClient({ real: ['_populateComposeCc'], page });

    await client._populateComposeCc(page, 'cc@example.de');

    assert.equal(mouseClicks.length, 0, 'ohne Box kein Mouse-Klick');
    assert.ok(clicks >= 2, 'Initial-Klick + Fallback-Klick ins Feld');
  });

  test('Keyboard-Absturz -> Best-Effort: kein Throw', async () => {
    const ccInput = { click: async () => {}, isVisible: async () => true, scrollIntoViewIfNeeded: async () => {}, boundingBox: async () => null, focus: () => {} };
    globalThis.document = { ...DEFAULT_DOC(), activeElement: { getAttribute: (a) => (a === 'aria-label' ? 'Cc' : null) } };
    const { page } = ccPage({ ccInput, typeThrows: 'CDP tot' });
    const { client } = setupClient({ real: ['_populateComposeCc'], page });

    const res = await client._populateComposeCc(page, 'cc@example.de');
    assert.equal(res, undefined, 'Ausnehmer werden geschluckt (best-effort)');
  });
});

// ===========================================================================
describe('_repairDraftCc', () => {
  test('targetPage + Edit-Button -> klicken, CC populate, Control+s, repaired true', async () => {
    const editBtn = { _clicked: false, click: async () => { editBtn._clicked = true; } };
    const page = makeHelperPage({
      dollar: async (sel) => (/Entwurf bearbeiten|Edit draft/i.test(sel) ? editBtn : null),
      keyboard: { press: async () => {}, type: async () => {}, insertText: async () => {} }
    });
    page.keyboard.press = async (k) => { page._pressed = (page._pressed || []).concat(k); };
    const { client, knobs } = setupClient({ page });

    const res = await client._repairDraftCc('cc@example.de', page);

    assert.deepEqual(res, { repaired: true });
    assert.equal(editBtn._clicked, true);
    assert.equal(knobs.populateCalls.length, 1);
    assert.equal(knobs.populateCalls[0].p, page);
    assert.equal(knobs.populateCalls[0].cc, 'cc@example.de');
    assert.ok(page._pressed.includes('Control+s'));
    assert.equal(knobs.getPageCalls, 0, 'targetPage vorhanden -> kein getPage');
  });

  test('ohne targetPage -> getPage, ohne Edit-Button direkt reparieren', async () => {
    const page = makeHelperPage({ dollar: async () => null });
    page.keyboard.press = async () => {};
    const { client, knobs } = setupClient({ page });

    const res = await client._repairDraftCc('cc@example.de');

    assert.deepEqual(res, { repaired: true });
    assert.equal(knobs.getPageCalls, 1);
    assert.equal(knobs.populateCalls.length, 1);
  });

  test('Populate wirft -> repaired false mit Grund', async () => {
    const page = makeHelperPage({ dollar: async () => null });
    const { client } = setupClient({ page, populateThrows: 'CDP-Kaputt' });

    const res = await client._repairDraftCc('cc@example.de', page);

    assert.equal(res.repaired, false);
    assert.match(res.reason, /CC-Reparatur fehlgeschlagen: CDP-Kaputt/);
  });
});