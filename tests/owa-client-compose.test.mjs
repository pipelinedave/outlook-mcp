import { test, describe, beforeEach, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import { OwaClient, DEFAULT_SIGNATURE_HTML, signatureHtmlToPlainText } from '../src/owa.js';
import { browserManager } from '../src/browser.js';

// Batch 2 der Outlook-Coverage-Kampagne: OwaClient.createDraft (DOM-Level).
// Harness analog tests/owa-client-mail.test.mjs, reduziert auf die von
// createDraft benoetigten Stellen (createRange/getSelection in den
// editor.evaluate-Callbacks; kein Selektor-Engine-TREE noetig, da
// waitForSelector/$ pro Test direkt gesteuert werden).

// --- Minimal-Fake-DOM: document.createRange + window.getSelection ----------
function withFakeDom(fn) {
  const prevDoc = globalThis.document;
  const prevWin = globalThis.window;
  globalThis.document = {
    createRange: () => ({
      selectNodeContents() {},
      collapse() {},
      setStart() {},
      setEnd() {}
    })
  };
  globalThis.window = {
    getSelection: () => ({ removeAllRanges() {}, addRange() {} })
  };
  // WICHTIG: await vor fn() — sonst laeuft der finally-Block durch, während
  // der async Testkoerper noch laeuft, und die Globals werden zu frueh
  // wiederhergestellt (ReferenceError in den evaluate-Callbacks).
  const result = (async () => fn())();
  return result.finally(() => {
    if (prevDoc === undefined) delete globalThis.document;
    else globalThis.document = prevDoc;
    if (prevWin === undefined) delete globalThis.window;
    else globalThis.window = prevWin;
  });
}

// --- Fake-Editor-Element (wie echtes ElementHandle: evaluate/click/focus) ---
function makeEditorEl({ attrs = {}, innerText = '', innerHTML = '' } = {}) {
  const el = {
    tagName: 'DIV',
    attrs: { ...attrs },
    innerText,
    innerHTML,
    children: [],
    getAttribute(name) {
      return Object.prototype.hasOwnProperty.call(this.attrs, name) ? this.attrs[name] : null;
    },
    get firstChild() {
      return this.children[0] || null;
    },
    focus() { this._focused = (this._focused || 0) + 1; },
    click() { this._clicked = (this._clicked || 0) + 1; },
    async evaluate(fn) { return fn(el); }
  };
  return el;
}

const REAL_EDITOR_ATTRS = { contenteditable: 'true', role: 'textbox', 'aria-label': 'Message body' };
const SIG_HTML = '<div id="Signature"><p>Sig-Inhalt</p></div>';

// --- Fake-Page mit Interaktions-Tracking ------------------------------------
function makePage({ waitForSelector = async () => null, $ = async () => null, insertText, goto } = {}) {
  const page = {
    gotos: [],
    pressedKeys: [],
    insertedTexts: [],
    url: () => 'https://outlook.office.com/mail/deeplink/compose',
    goto: async (u) => {
      page.gotos.push(u);
      if (goto) return goto(u);
    },
    waitForTimeout: async () => {},
    waitForSelector: async (sel, opts) => waitForSelector(sel, opts),
    $: async (sel) => $(sel),
    evaluate: async (fn, ...args) => fn(...args),
    keyboard: {
      insertText: async (t) => {
        page.insertedTexts.push(t);
        if (insertText) return insertText(t);
      },
      press: async (k) => {
        page.pressedKeys.push(k);
      }
    }
  };
  return page;
}

function makeClient(page) {
  const client = new OwaClient('test-realm.invalid'); // unbekannt -> loadSignatureTemplate null
  client.getPage = async () => page;
  return client;
}

// browserManager.getContext isoliert stubben (Prototype-Methode -> delete beim Restore)
let ctxStubHadOwn = false;
let ctxStubOrig = null;
beforeEach(() => {
  ctxStubHadOwn = Object.prototype.hasOwnProperty.call(browserManager, 'getContext');
  ctxStubOrig = browserManager.getContext;
  browserManager.getContext = () => null;
});
afterEach(() => {
  if (ctxStubHadOwn) browserManager.getContext = ctxStubOrig;
  else delete browserManager.getContext;
});

describe('OwaClient createDraft: Validierung & Editor-Erkennung', () => {
  test('body fehlt/leer -> Throw VOR jedem Page-Zugriff', async () => {
    const client = new OwaClient('test-realm.invalid');
    let getPageCalls = 0;
    client.getPage = async () => { getPageCalls++; return makePage(); };
    for (const bad of ['', '   ', null, undefined]) {
      await assert.rejects(
        () => client.createDraft({ to: 'a@b.de', subject: 'x', body: bad }),
        /body.*erforderlich/i
      );
    }
    assert.equal(getPageCalls, 0, 'Validierung muss vor getPage erfolgen');
  });

  test('Editor fehlt -> genau EIN Recovery-Goto, dann ehrlicher Throw mit Diagnostik', async () => {
    await withFakeDom(async () => {
      let wsCalls = 0;
      const page = makePage({ waitForSelector: async () => { wsCalls++; return null; } });
      const client = makeClient(page);
      await assert.rejects(
        () => client.createDraft({ to: 'a@b.de', subject: 'S', body: 'B' }),
        (e) => {
          assert.match(e.message, /Compose-Editor.*nicht gefunden/s);
          assert.match(e.message, /nichts gespeichert/);
          assert.match(e.message, /Diagnostik/);
          assert.match(e.message, /URL nach dem 1\. Versuch/);
          return true;
        }
      );
      assert.equal(page.gotos.length, 2, 'exakt ein Recovery-Goto (kein Loop)');
      assert.equal(wsCalls, 2);
    });
  });

  test('Wrapper-Knoten (kein echter Editor) -> Throw, es wird nichts getippt', async () => {
    await withFakeDom(async () => {
      const wrapper = makeEditorEl({ attrs: { 'aria-label': 'Message body' } }); // kein contenteditable/role
      const page = makePage({ waitForSelector: async () => wrapper });
      const client = makeClient(page);
      await assert.rejects(
        () => client.createDraft({ to: 'a@b.de', subject: 'S', body: 'B' }),
        /kein echter Editor/
      );
      assert.equal(page.insertedTexts.length, 0);
      assert.equal(page.pressedKeys.length, 0);
    });
  });

  test('Caret kann nicht gesetzt werden -> Abbruch ohne Insertion oder Speichern', async () => {
    await withFakeDom(async () => {
      globalThis.document.createRange = () => { throw new Error('Range nicht verfügbar'); };
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      await assert.rejects(() => client.createDraft({ body: 'Hallo' }), /Cursor konnte.*nicht gesetzt/);
      assert.deepEqual(page.insertedTexts, []);
      assert.ok(!page.pressedKeys.includes('Control+s'));
    });
  });
});

describe('OwaClient createDraft: Happy-Pfade & Signatur-Fallback', () => {
  test('Signatur-Fallback: Realm ohne Template -> DEFAULT_SIGNATURE_HTML per CDP angehaengt', async () => {
    await withFakeDom(async () => {
      const expectedSigText = signatureHtmlToPlainText(DEFAULT_SIGNATURE_HTML);
      const editor = makeEditorEl({
        attrs: REAL_EDITOR_ATTRS,
        innerText: '',
        innerHTML: '<div>kein Signatur-Marker</div>'
      });
      const page = makePage({
        waitForSelector: async () => editor,
        insertText: (t) => { editor.innerText = t + editor.innerText; }
      });
      const client = makeClient(page);
      client.verifyPersistedDraftBody = async (expected) => ({
        verified: true, match: 'exact', diff: null, detail: 'ok',
        text: `${expected}\n\n${expectedSigText}`
      });

      const res = await client.createDraft({ to: 'to@example.de', subject: 'Betreff', body: 'Hallo zusammen' });

      assert.equal(res.success, true);
      assert.equal(res.bodyInsertSource, 'cdp-insertText');
      assert.equal(res.persistedBodyVerified, true);
      assert.equal(res.folder, 'Entwürfe (Drafts)');
      assert.equal(res.signaturePresent, 'unverified', 'unbekannter Realm -> kein Template -> null');
      assert.ok(res.sigFallback, 'sigFallback muss diagnostisch im Return stehen');
      assert.equal(res.sigFallback.attempted, true);
      assert.equal(res.sigFallback.injected, Boolean(expectedSigText));
      if (expectedSigText) {
        assert.ok(
          page.insertedTexts.some((t) => t.startsWith('\n\n') && t.includes(expectedSigText.slice(0, 40))),
          'Fallback-Signatur muss als fuehrende Leerzeilen vorangestellt sein'
        );
      }
      assert.ok(page.pressedKeys.includes('Control+s'));
      assert.match(res.message, /gespeichert und im gespeicherten Zustand verifiziert/);
    });
  });

  test('verifyPersistedDraftBody: nicht auffindbarer Draft und Fehler bleiben unverified', async () => {
    await withFakeDom(async () => {
      const client = new OwaClient('test-realm.invalid');
      client.navigateFolder = async () => {};
      client.getPage = async () => ({
        evaluate: async (fn) => {
          globalThis.document.querySelectorAll = () => [];
          return fn();
        }
      });

      const missing = await client.verifyPersistedDraftBody('Expected');
      assert.equal(missing.verified, null);
      assert.match(missing.detail, /nicht in der Entwurfsliste/);

      client.navigateFolder = async () => { throw new Error('draft navigation failed'); };
      const failed = await client.verifyPersistedDraftBody('Expected');
      assert.equal(failed.verified, null);
      assert.match(failed.detail, /draft navigation failed/);
    });
  });

  test('verifyPersistedDraftBody: exakter/fuzzy Text und Empfängeroption werden aus geöffnetem Draft gelesen', async () => {
    await withFakeDom(async () => {
      const client = new OwaClient('test-realm.invalid');
      client.navigateFolder = async () => {};
      let evalCount = 0;
      const page = {
        evaluate: async (fn) => {
          evalCount++;
          if (evalCount % 2 === 1) {
            globalThis.document = {
              querySelectorAll: () => [{
                innerText: '[Draft] Subject',
                getAttribute: () => 'draft-1',
                click() { this.clicked = true; }
              }]
            };
          } else {
            globalThis.document = {
              querySelectorAll: () => [],
              querySelector: (sel) => sel.includes('contenteditable')
                ? { innerText: 'Expected text', textContent: 'Expected text' }
                : null,
              body: { innerText: '' }
            };
          }
          return fn();
        }
      };
      client.getPage = async () => page;
      client._extractRecipientsFromCompose = async () => ({ to: ['to@example.de'], cc: [] });

      const exact = await client.verifyPersistedDraftBody('Expected text', { withRecipients: true });
      assert.equal(exact.verified, true);
      assert.equal(exact.match, 'exact');
      assert.deepEqual(exact.recipients.to, ['to@example.de']);
      const fuzzy = await client.verifyPersistedDraftBody('expected text\nignored line');
      assert.equal(fuzzy.match, 'fuzzy');
      assert.equal(fuzzy.verified, true);
    });
  });

  test('Signatur bereits im Editor -> kein Fallback, sigFallback fehlt im Return', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({
        attrs: REAL_EDITOR_ATTRS,
        innerText: 'David Hallmann adesso SE',
        innerHTML: SIG_HTML
      });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({
        method: 'cdp-insertText', editorText: 'Hallo zusammen\n\nDavid Hallmann adesso SE', match: 'exact'
      });
      client.verifyPersistedDraftBody = async () => ({
        verified: true, match: 'exact', diff: null, detail: 'ok', text: 'Hallo zusammen David Hallmann'
      });

      const res = await client.createDraft({ to: 'to@example.de', subject: 'S', body: 'Hallo zusammen' });

      assert.equal(res.success, true);
      assert.equal(res.sigFallback, undefined);
      assert.equal(page.insertedTexts.length, 0, 'kein Fallback bei vorhandener Signatur');
    });
  });

  test('Compose-DeepLink oeffnet neuen Tab -> Wechsel auf Mail-Page, Auth-Popup ignoriert', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const mailPage = makePage();
      mailPage.url = () => 'https://outlook.office.com/mail/inbox';
      const composePage = makePage({ waitForSelector: async () => editor });
      composePage.url = () => 'https://outlook.office.com/mail/deeplink/compose?to=x';
      const popupPage = makePage();
      popupPage.url = () => 'https://login.microsoftonline.com/common/oauth2/authorize';
      let ctxCalls = 0;
      browserManager.getContext = () => ({
        pages: () => (ctxCalls++ === 0 ? [mailPage] : [mailPage, composePage, popupPage])
      });

      const client = new OwaClient('test-realm.invalid');
      client.getPage = async () => mailPage;
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client.verifyPersistedDraftBody = async () => ({ verified: true, match: 'exact', detail: 'ok', text: 'Hallo SIG' });

      const res = await client.createDraft({ to: 'a@b.de', subject: 'S', body: 'Hallo' });

      assert.equal(res.success, true);
      assert.equal(client.getLastPage(), composePage, 'activePage muss die neue Mail-Page sein');
    });
  });
});

describe('OwaClient createDraft: Abbruchpfade (nichts gespeichert)', () => {
  test('Insertion total fehlgeschlagen -> Throw mit Soll/Ist, kein Control+s', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG-BESTAND' });
      const page = makePage({
        waitForSelector: async () => editor,
        insertText: () => { throw new Error('insertText nicht verfuegbar'); }
      });
      const client = makeClient(page);
      await assert.rejects(
        () => client.createDraft({ to: 'a@b.de', subject: 'S', body: 'Hallo Welt' }),
        (e) => {
          assert.match(e.message, /Entwurfstext konnte NICHT/);
          assert.match(e.message, /nichts gespeichert/);
          assert.match(e.message, /Soll\/Ist/);
          return true;
        }
      );
      assert.ok(page.pressedKeys.includes('Control+z'), 'Teil-Insertion muss rueckgaengig gemacht werden');
      assert.ok(!page.pressedKeys.includes('Control+s'), 'bei Misserfolg wird NICHT gespeichert');
    });
  });

  test('Signatur geht bei der Insertion verloren -> ABBRUCH, kein Speichern', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'Wichtige Signatur' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({
        method: 'cdp-insertText', editorText: 'NUR BODY OHNE SIGNATUR', match: 'exact'
      });
      await assert.rejects(
        () => client.createDraft({ to: 'a@b.de', subject: 'S', body: 'NUR BODY' }),
        /Signatur verloren/
      );
      assert.ok(!page.pressedKeys.includes('Control+s'));
    });
  });
});

describe('OwaClient createDraft: CC-Befuellung & persistierter Nachweis', () => {
  test('CC als Chips persistiert -> success:true mit vollstaendigem ccMeta', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client._populateComposeCc = async () => {};
      client._extractRecipientsFromCompose = async () => ({ to: ['to@example.de'], cc: ['cc@example.de'] });
      client.verifyPersistedDraftBody = async (expected, opts) => {
        assert.equal(opts.withRecipients, true, 'bei CC-Auftrag muessen persistierte Empfänger mitgelesen werden');
        return {
          verified: true, match: 'exact', diff: null, detail: 'ok', text: 'Hallo',
          recipients: { to: ['to@example.de'], cc: ['cc@example.de'] }
        };
      };

      const res = await client.createDraft({ to: 'to@example.de', cc: ['cc@example.de'], subject: 'S', body: 'Hallo' });

      assert.equal(res.success, true);
      assert.equal(res.ccPersisted, true);
      assert.equal(res.ccLocation, 'cc');
      assert.equal(res.ccMergedIntoCompose, true);
      assert.equal(res.ccRequested, 'cc@example.de');
      assert.deepEqual(res.recipients, { to: ['to@example.de'], cc: ['cc@example.de'] });
      assert.match(res.message, /CC-Empfänger sind im gespeicherten Draft nachweisbar/);
    });
  });

  test('CC fehlt im persistierten Draft + Reparatur erfolglos -> success:false (ehrlich)', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client._populateComposeCc = async () => {};
      client._extractRecipientsFromCompose = async () => ({ to: ['to@example.de'], cc: [] });
      client.verifyPersistedDraftBody = async () => ({
        verified: true, match: 'exact', diff: null, detail: 'ok', text: 'Hallo',
        recipients: { to: ['to@example.de'], cc: [] }
      });
      client._repairDraftCc = async () => ({ repaired: false, reason: 'kein Cc-Feld im Draft gefunden' });

      const res = await client.createDraft({ to: 'to@example.de', cc: 'cc@example.de', subject: 'S', body: 'Hallo' });

      assert.equal(res.success, false);
      assert.equal(res.persistedBodyVerified, true, 'Body ist verifiziert — nur das CC fehlt');
      assert.equal(res.ccPersisted, false);
      assert.equal(res.ccRepaired, false);
      assert.equal(res.ccMergedIntoCompose, false);
      assert.match(res.message, /PERSISTIERTEN Draft NICHT/);
      assert.match(res.message, /bleibt in "Entwürfe" liegen/);
    });
  });

  test('persistierter Text nicht nachweisbar -> success:false, Draft bleibt zur Sichtung liegen', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client.verifyPersistedDraftBody = async () => ({
        verified: null, detail: 'Draft nach dem Speichern nicht in der Entwurfsliste auffindbar.'
      });

      const res = await client.createDraft({ to: 'a@b.de', subject: 'S', body: 'Hallo' });

      assert.equal(res.success, false);
      assert.equal(res.persistedBodyVerified, 'unverified');
      assert.match(res.message, /NICHT nachweisbar/);
      assert.match(res.message, /bleibt zur Sichtung/);
      assert.match(res.message, /wurde NICHT automatisch gelöscht/);
    });
  });

  test('persistierter Text explizit falsch -> success:false, nicht unverified', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client.verifyPersistedDraftBody = async () => ({ verified: false, detail: 'Text weicht ab.', diff: { expected: 'Hallo' } });

      const result = await client.createDraft({ body: 'Hallo' });

      assert.equal(result.success, false);
      assert.equal(result.persistedBodyVerified, false);
      assert.match(result.message, /Text weicht ab/);
    });
  });

  test('leeres to und subject werden defensiv als leere Strings behandelt', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client.verifyPersistedDraftBody = async () => ({ verified: true, match: 'exact', text: 'Hallo', recipients: { to: [], cc: [] } });
      const result = await client.createDraft({ body: 'Hallo' });
      assert.equal(result.success, true);
      assert.equal(result.to, '');
      assert.equal(result.subject, '');
      const params = new URL(page.gotos[0]).searchParams;
      assert.equal(params.get('to'), '');
      assert.equal(params.get('subject'), '');
    });
  });

  test('Empfänger-Array wird als Semikolonliste zurückgegeben', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client.verifyPersistedDraftBody = async () => ({ verified: true, match: 'exact', text: 'Hallo', recipients: { to: [], cc: [] } });

      const result = await client.createDraft({ to: ['a@example.de', 'b@example.de'], subject: 'S', body: 'Hallo' });

      assert.equal(result.success, true);
      assert.equal(result.to, 'a@example.de; b@example.de');
    });
  });

  test('CC-Array wird normalisiert und im Erfolgsnachweis verwendet', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client._populateComposeCc = async (_page, cc) => assert.equal(cc, 'a@example.de; b@example.de');
      client._extractRecipientsFromCompose = async () => ({ to: [], cc: ['a@example.de', 'b@example.de'] });
      client.verifyPersistedDraftBody = async () => ({
        verified: true, match: 'exact', text: 'Hallo',
        recipients: { to: [], cc: ['a@example.de', 'b@example.de'] }
      });

      const result = await client.createDraft({ body: 'Hallo', cc: ['a@example.de', 'b@example.de'] });

      assert.equal(result.success, true);
      assert.equal(result.ccRequested, 'a@example.de; b@example.de');
      assert.equal(result.ccPersisted, true);
    });
  });
});

// ---------------------------------------------------------------------------
// Cluster B7 (2027-01-02): createDraft — Signatur-Re-Poll, CC-Heilung und
// Persistenz-Meta-Zweige (Records 5562, 5578-5589, 5599, 5606-5608, 5625-5627,
// 5634, 5644-5647, 5666, 5669, 5676, 5687, 5696). Die bestehenden Tests
// decken Happy-Path + ccPersisted-false-ohne-Reparatur; hier die Uebrigen.
// ---------------------------------------------------------------------------
describe('OwaClient createDraft: Signatur-Re-Poll, CC-Heilung und Persistenz-Meta (Cluster B7)', () => {
  test('editor vor dem Speichern gefunden -> Fokus wird gesetzt (editorBeforeSave-Weg)', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      // Echtes ElementHandle.focus() liefert ein Promise — Production-Kette
      // 5563 ist `focus().catch(...)`, der Fake muss das abbilden.
      editor.focus = () => { editor._focused = (editor._focused || 0) + 1; return Promise.resolve(); };
      const seenSels = [];
      const page = makePage({
        waitForSelector: async () => editor,
        $: async (sel) => { seenSels.push(sel); return editor; }
      });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client.verifyPersistedDraftBody = async () => ({ verified: true, match: 'exact', text: 'Hallo', recipients: { to: [], cc: [] } });

      const res = await client.createDraft({ to: 'to@example.de', subject: 'S', body: 'Hallo' });

      assert.equal(res.success, true);
      assert.ok(seenSels.length >= 1, 'EDITOR_SEL wurde vor dem Speichern abgefragt (5561)');
      // Zwei Fokus-Aufrufe: caretPlaced-Evaluate (5513) + editorBeforeSave.focus (5563).
      // Laeuft der editorBeforeSave-Zweig NICHT, waere es nur einer.
      assert.equal(editor._focused, 2, 'Fokus vor dem Speichern gesetzt (5562-Wahr-Seite)');
      assert.deepEqual(page.pressedKeys, ['Control+s']);
    });
  });

  test('Signatur fehlt im persistierten Draft -> Re-Poll findet sie (signatureRepoll)', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = new OwaClient('adesso.de'); // echtes Template -> Pruefbasis
      client.getPage = async () => page;
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      let calls = 0;
      client.verifyPersistedDraftBody = async () => {
        calls++;
        return calls === 1
          ? { verified: true, match: 'exact', diff: null, detail: 'ok', text: 'Hallo ohne Signaturzeile' }
          : { verified: true, match: 'exact', diff: null, detail: 'ok', text: 'Hallo\n\nDavid Hallmann\nE david.hallmann@adesso.de\nwww.adesso.de' };
      };

      const res = await client.createDraft({ to: 'to@example.de', subject: 'S', body: 'Hallo' });

      assert.equal(res.success, true);
      assert.equal(res.signaturePresent, true, 'Re-Poll hat die Signatur nachgewiesen');
      assert.equal(res.signatureRepoll, true, 'Repoll-Marker steht im Meta');
      assert.equal(res.signatureRealm, 'adesso.de');
      assert.equal(calls, 2, 'erster Read + genau ein Re-Poll');
    });
  });

  test('Signatur bleibt nach Re-Poll fehlend -> signaturePresent:false, kein Repoll-Marker', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = new OwaClient('adesso.de');
      client.getPage = async () => page;
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      let calls = 0;
      client.verifyPersistedDraftBody = async () => {
        calls++;
        return { verified: true, match: 'exact', diff: null, detail: 'ok', text: 'Hallo ohne Signatur' };
      };

      const res = await client.createDraft({ to: 'to@example.de', subject: 'S', body: 'Hallo' });

      assert.equal(res.success, true, 'Body ist verifiziert — die Signatur ist nur Meta-Bekundung');
      assert.equal(res.signaturePresent, false);
      assert.equal(res.signatureRepoll, undefined, 'ohne Erfolg wird NICHT repoll gemeldet (5588-Falsch-Seite)');
      assert.equal(calls, 2);
    });
  });

  test('Realm leer -> signatureRealm undefined (5589-Rechtsaste)', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client.realm = ''; // falsy Realm -> loadSignatureTemplate null -> unverified
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client.verifyPersistedDraftBody = async () => ({ verified: true, match: 'exact', text: 'Hallo', recipients: { to: [], cc: [] } });

      const res = await client.createDraft({ to: 'to@example.de', subject: 'S', body: 'Hallo' });

      assert.equal(res.success, true);
      assert.equal(res.signaturePresent, 'unverified');
      assert.equal(res.signatureRealm, undefined, 'leerer Realm wird nicht als Realm gemeldet');
    });
  });

  test('CC angefordert, persistierte Empfänger fehlen -> Fallback + Reparatur schlägt fehl', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client._populateComposeCc = async () => {};
      client._extractRecipientsFromCompose = async () => ({ to: [], cc: [] });
      client.verifyPersistedDraftBody = async () => ({ verified: true, match: 'exact', diff: null, detail: 'ok', text: 'Hallo' }); // OHNE recipients
      client._repairDraftCc = async () => ({ repaired: false, reason: 'kein Cc-Feld im Draft gefunden' });

      const res = await client.createDraft({ to: 'to@example.de', cc: 'cc@example.de', subject: 'S', body: 'Hallo' });

      assert.equal(res.success, false);
      assert.equal(res.ccPersisted, false);
      assert.equal(res.ccRepaired, false);
      assert.deepEqual(res.recipients, { to: [], cc: [] }, 'Fallback-Struktur statt undefined (5599-Rechtsaste)');
      assert.equal(res.ccRepairReason, 'kein Cc-Feld im Draft gefunden');
    });
  });

  test('Reparatur gelingt und Re-Read findet die CC-Chips -> success mit ccRepaired-Meta', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client._populateComposeCc = async () => {};
      client._extractRecipientsFromCompose = async () => ({ to: ['to@example.de'], cc: [] });
      client.verifyPersistedDraftBody = async () => ({
        verified: true, match: 'exact', diff: null, detail: 'ok', text: 'Hallo',
        recipients: { to: ['to@example.de'], cc: [] }
      });
      client._repairDraftCc = async () => ({ repaired: true, reason: 'Chips neu gesetzt' });
      client._readPersistedDraftRecipients = async () => ({ found: true, recipients: { to: ['to@example.de'], cc: ['cc@example.de'] } });

      const res = await client.createDraft({ to: 'to@example.de', cc: 'cc@example.de', subject: 'S', body: 'Hallo' });

      assert.equal(res.success, true);
      assert.equal(res.ccPersisted, true);
      assert.equal(res.ccLocation, 'cc');
      assert.equal(res.ccRepaired, true);
      assert.equal(res.ccRepairReason, 'Chips neu gesetzt');
      assert.deepEqual(res.recipients.cc, ['cc@example.de'], 'Re-Read-Empfänger wins (5608-Wahr-Seite)');
      assert.equal(res.ccMergedIntoCompose, false, 'Compose-Chips wurden nicht als persistiert nachgewiesen');
    });
  });

  test('Reparatur meldet Erfolg, Re-Read findet aber nichts -> success:false mit ccRepaired:true', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client._populateComposeCc = async () => {};
      client._extractRecipientsFromCompose = async () => ({ to: ['to@example.de'], cc: [] });
      client.verifyPersistedDraftBody = async () => ({
        verified: true, match: 'exact', diff: null, detail: 'ok', text: 'Hallo',
        recipients: { to: ['to@example.de'], cc: [] }
      });
      client._repairDraftCc = async () => ({ repaired: true, reason: 'Chips neu gesetzt' });
      client._readPersistedDraftRecipients = async () => ({ found: false });

      const res = await client.createDraft({ to: 'to@example.de', cc: 'cc@example.de', subject: 'S', body: 'Hallo' });

      assert.equal(res.success, false, 'ohne belegte Chips bleibt es ehrlich negativ');
      assert.equal(res.ccPersisted, false);
      assert.equal(res.ccRepaired, true, 'der Reparaturversuch selbst ist dokumentiert');
    });
  });

  test('CC landete unter "An" statt "Cc" -> ccNote im Meta und in der Warnung', async () => {
    await withFakeDom(async () => {
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: 'Hallo\n\nSIG', match: 'exact' });
      client._populateComposeCc = async () => {};
      client._extractRecipientsFromCompose = async () => ({ to: [], cc: [] });
      client.verifyPersistedDraftBody = async () => ({
        verified: true, match: 'exact', diff: null, detail: 'ok', text: 'Hallo',
        recipients: { to: ['cc@example.de'], cc: [] }
      });

      const res = await client.createDraft({ to: 'to@example.de', cc: 'cc@example.de', subject: 'S', body: 'Hallo' });

      assert.equal(res.success, false);
      assert.equal(res.ccPersisted, false);
      assert.equal(res.ccLocation, 'to', 'Zustellung unter "An" belegbar (5601-Wahr-Seite)');
      assert.match(res.ccNote, /unter "An" statt "Cc"/);
      assert.match(res.message, /unter "An" statt "Cc"/, 'ccNote steht auch in der Message (5676-Wahr-Seite)');
    });
  });

  test('langer Text + fuzzy-Match -> Preview gekuerzt, bodySollIst und Abweichungs-Hinweis', async () => {
    await withFakeDom(async () => {
      const longBody = 'Z'.repeat(250);
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: longBody + '\n\nSIG', match: 'fuzzy' });
      client.verifyPersistedDraftBody = async () => ({
        verified: true, match: 'fuzzy', diff: { expected: longBody, actual: longBody.slice(0, 100) }, detail: 'annaehernd', text: longBody.slice(0, 100)
      });

      const res = await client.createDraft({ to: 'to@example.de', subject: 'S', body: longBody });

      assert.equal(res.success, true);
      assert.equal(res.bodyMatch, 'fuzzy');
      assert.deepEqual(res.bodySollIst, { expected: longBody, actual: longBody.slice(0, 100) }, 'Soll/Ist-Diff bei fuzzy (5634)');
      assert.equal(res.preview, longBody.substring(0, 200) + '...', 'Preview auf 200 Zeichen gekuerzt (5687)');
      assert.match(res.message, /mit Abweichungen —siehe bodySollIst|mit Abweichungen — siehe bodySollIst/, 'Abweichungs-Hinweis in der Erfolgs-Message (5696)');
    });
  });

  test('langer Text + CC + nicht nachweisbar -> Preview gekuerzt, ccRequested:false-Meta', async () => {
    await withFakeDom(async () => {
      const longBody = 'Y'.repeat(250);
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: longBody + '\n\nSIG', match: 'exact' });
      client._populateComposeCc = async () => {};
      client._extractRecipientsFromCompose = async () => ({ to: [], cc: [] });
      client.verifyPersistedDraftBody = async () => ({ verified: false, detail: 'Text weicht ab.', diff: { expected: longBody, actual: '' } });

      const res = await client.createDraft({ to: 'to@example.de', cc: 'cc@example.de', subject: 'S', body: longBody });

      assert.equal(res.success, false);
      assert.equal(res.persistedBodyVerified, false, 'verified:false ist != unverified (5646-Falsch-Seite)');
      assert.equal(res.preview, longBody.substring(0, 200) + '...', 'Preview gekuerzt (5644)');
      assert.equal(res.ccRequested, 'cc@example.de', 'CC-Auftrag bleibt im negativen Return sichtbar (5647)');
      assert.equal(res.ccPersisted, false);
    });
  });

  test('langer Text + CC nicht persistiert -> Preview im cc-negativen Return gekuerzt', async () => {
    await withFakeDom(async () => {
      const longBody = 'X'.repeat(250);
      const editor = makeEditorEl({ attrs: REAL_EDITOR_ATTRS, innerHTML: SIG_HTML, innerText: 'SIG' });
      const page = makePage({ waitForSelector: async () => editor });
      const client = makeClient(page);
      client._injectBodyText = async () => ({ method: 'cdp-insertText', editorText: longBody + '\n\nSIG', match: 'exact' });
      client._populateComposeCc = async () => {};
      client._extractRecipientsFromCompose = async () => ({ to: [], cc: [] });
      client.verifyPersistedDraftBody = async () => ({
        verified: true, match: 'exact', diff: null, detail: 'ok', text: longBody,
        recipients: { to: ['to@example.de'], cc: [] }
      });
      client._repairDraftCc = async () => ({ repaired: false, reason: 'kein Cc-Feld' });

      const res = await client.createDraft({ to: 'to@example.de', cc: 'cc@example.de', subject: 'S', body: longBody });

      assert.equal(res.success, false);
      assert.equal(res.persistedBodyVerified, true, 'Body OK — nur das CC fehlt');
      assert.equal(res.preview, longBody.substring(0, 200) + '...', 'Preview auch hier gekuerzt (5666)');
      assert.equal(res.ccPersisted, false);
      assert.equal(res.ccMergedIntoCompose, false, 'ccMergeResult-Spread im negativen Return (5669)');
    });
  });
});
