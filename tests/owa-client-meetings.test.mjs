import { test, describe, beforeEach, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import { OwaClient } from '../src/owa.js';
import { browserManager } from '../src/browser.js';

// Batch 3 der Outlook-Coverage-Kampagne: Termin-RSVP-Pfade
// (_locateMeetingInvite, acceptMeeting, declineMeeting).
// Alle Flows laufen ueber Element-Handles (getAttribute/innerText()-Methoden/
// click); die Bestaetigungsdialog-Erkennung läuft ueber document.querySelectorAll
// im page.evaluate-Callback (fakeDoc-Elemente mit innerText als PROPERTY).

// --- Fake-DOM fuer die confirmBtn-evaluate-Callbacks ------------------------
function withFakeDom({ querySelectorAllResult = [] } = {}, fn) {
  const prevDoc = globalThis.document;
  globalThis.document = {
    body: { innerText: '' },
    querySelector: () => null,
    querySelectorAll: () => querySelectorAllResult
  };
  const result = (async () => fn())();
  return result.finally(() => {
    if (prevDoc === undefined) delete globalThis.document;
    else globalThis.document = prevDoc;
  });
}

function fakeDocBtn({ text = '', ariaLabel = null } = {}) {
  return {
    innerText: text,
    getAttribute: (a) => (a === 'aria-label' ? ariaLabel : null)
  };
}

// --- Handle-Fake (Playwright-ElementHandle-aehnlich) --------------------------
function makeHandle({ attrs = {}, text = '', onClick, onType, onFill } = {}) {
  const h = {
    _clicks: 0,
    _typed: [],
    _filled: [],
    async click() { h._clicks++; if (onClick) return onClick(h); },
    async getAttribute(a) { return Object.prototype.hasOwnProperty.call(attrs, a) ? attrs[a] : null; },
    async innerText() { return text; },
    async type(t) { h._typed.push(t); if (onType) onType(t); },
    async fill(v) { h._filled.push(v); if (onFill) onFill(v); },
    async evaluate(fn, ...args) { return fn(h, ...args); }
  };
  return h;
}

// --- Fake-Page mit Selektor-Routing -------------------------------------------
function makePage({ $, $$, waitForSelector, evaluateButtons = [] } = {}) {
  const page = {
    gotos: [],
    pressedKeys: [],
    url: () => 'https://outlook.office.com/mail/inbox',
    goto: async (u) => { page.gotos.push(u); },
    waitForTimeout: async () => {},
    waitForSelector: async (sel, opts) => (waitForSelector ? waitForSelector(sel, opts) : null),
    $: async (sel) => ($ ? $(sel) : null),
    $$: async (sel) => ($$ ? $$(sel) : []),
    evaluate: async (fn, ...args) => fn(...args),
    keyboard: {
      type: async (t) => { page.pressedKeys.push(`type:${t}`); },
      press: async (k) => { page.pressedKeys.push(k); },
      insertText: async () => {}
    }
  };
  return page;
}

// Selektor-Routing-Helfer
function isSearchSel(sel) { return /topSearchInput|aria-label\*="Search"|placeholder\*="Search"/i.test(sel); }
function isRowSel(sel) { return /data-convid|role="option"/i.test(sel); }
function isPaneSel(sel) { return /role="main"|Reading Pane|Lesebereich|ItemPartView/i.test(sel); }
function isDirectAcceptSel(sel) { return /aria-label="Accept the meeting"|aria-label\*="Accept the meeting"|aria-label="Annehmen"|aria-label\*="Annehmen"/i.test(sel); }
function isDirectDeclineSel(sel) { return /aria-label="Decline the meeting"|aria-label\*="Decline the meeting"|aria-label="Absagen"|aria-label\*="Absagen"/i.test(sel); }
function isButtonScanSel(sel) { return /button\[aria-label\]|button\[title\]|role="button"\]\[aria-label\]/i.test(sel); }
function isMenuItemSel(sel) { return /role="menuitem"|role="option"|menuitemradio/i.test(sel); }
function isSendResponseTextSel(sel) { return /has-text\("Antwort senden"\)|has-text\("Send the response"\)/i.test(sel); }
function isNoSendSel(sel) { return /Keine Antwort senden|Do not send a response/i.test(sel); }
function isEditResponseSel(sel) { return /Antwort bearbeiten|Edit the response/i.test(sel); }
function isSendenSel(sel) { return /aria-label="Senden"|aria-label="Send"|has-text\("Senden"\)|has-text\("Send"\)/i.test(sel); }
function isEditorSel(sel) { return /contenteditable="true".*(Message body|Nachrichtentext)|role="textbox".*(Message body|Nachrichtentext)/i.test(sel); }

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

function stubLocate(client, page, readingPane) {
  client._locateMeetingInvite = async () => ({ page, readingPane });
}

describe('_locateMeetingInvite: Lokalisierung der Termineinladung', () => {
  test('Suchpfad: Suchfeld fehlt -> Throw', async () => {
    await withFakeDom({}, async () => {
      const page = makePage({ waitForSelector: async (sel) => (isSearchSel(sel) ? null : null) });
      const client = new OwaClient('test-realm.invalid');
      client.getPage = async () => page;
      await assert.rejects(
        () => client._locateMeetingInvite({ searchQuery: 'Team-Meeting' }),
        /Suchfeld in Outlook Web nicht gefunden/
      );
    });
  });

  test('Suchpfad: keine Trefferzeile -> Throw mit Suchbegriff', async () => {
    await withFakeDom({}, async () => {
      const searchInput = makeHandle();
      const page = makePage({
        waitForSelector: async (sel) => {
          if (isSearchSel(sel)) return searchInput;
          if (isRowSel(sel)) return null;
          return null;
        }
      });
      const client = new OwaClient('test-realm.invalid');
      client.getPage = async () => page;
      await assert.rejects(
        () => client._locateMeetingInvite({ searchQuery: 'Team-Meeting' }),
        /Keine E-Mail für Suchbegriff "Team-Meeting" gefunden/
      );
      assert.deepEqual(searchInput._filled, ['']);
      assert.deepEqual(searchInput._typed, ['Team-Meeting']);
      assert.ok(page.pressedKeys.includes('Enter'));
    });
  });

  test('Suchpfad Happy: Titelzeile geklickt + Lesebereich zurueckgegeben', async () => {
    await withFakeDom({}, async () => {
      const searchInput = makeHandle();
      const row = makeHandle();
      const pane = makeHandle();
      const page = makePage({
        waitForSelector: async (sel) => {
          if (isSearchSel(sel)) return searchInput;
          if (isRowSel(sel)) return row;
          if (isPaneSel(sel)) return pane;
          return null;
        }
      });
      const client = new OwaClient('test-realm.invalid');
      client.getPage = async () => page;
      const res = await client._locateMeetingInvite({ searchQuery: 'Q' });
      assert.equal(res.page, page);
      assert.equal(res.readingPane, pane);
      assert.ok(row._clicks === 1);
      assert.ok(page.gotos.length === 1 && /\/mail\/inbox/.test(page.gotos[0]));
    });
  });

  test('ID-Pfad: Zielkonv im zweiten Scroll-Durchlauf gefunden + geklickt', async () => {
    await withFakeDom({}, async () => {
      const rowOther = makeHandle({ attrs: { 'data-convid': 'other-cid' } });
      const rowTarget = makeHandle({ attrs: { 'data-convid': 'cid-target' } });
      let scan = 0;
      const page = makePage({
        $$: async (sel) => {
          if (!isRowSel(sel)) return [];
          scan++;
          return scan === 1 ? [rowOther] : [rowOther, rowTarget];
        },
        waitForSelector: async (sel) => (isPaneSel(sel) ? makeHandle() : null)
      });
      const client = new OwaClient('test-realm.invalid');
      client.getPage = async () => page;
      let navCalls = [];
      client.navigateFolder = async (f) => { navCalls.push(f); };

      await client._locateMeetingInvite({ targetId: 'cid-target', folder: 'inbox' });

      assert.deepEqual(navCalls, ['inbox']);
      assert.ok(scan >= 2, 'Scroll-Enumeration mussgelaufen sein');
      assert.ok(rowTarget._clicks === 1);
      assert.ok(rowOther._clicks === 0);
    });
  });

  test('ID-Pfad: nach 50 Durchlaeufen ohne Ziel -> ehrlicher Throw', async () => {
    await withFakeDom({}, async () => {
      const rowOther = makeHandle({ attrs: { 'data-convid': 'other-cid' } });
      let scan = 0;
      const page = makePage({
        $$: async (sel) => {
          if (!isRowSel(sel)) return [];
          scan++;
          return [rowOther];
        }
      });
      const client = new OwaClient('test-realm.invalid');
      client.getPage = async () => page;
      await assert.rejects(
        () => client._locateMeetingInvite({ targetId: 'missing-cid' }),
        /Einladung mit ID "missing-cid" konnte im Ordner nicht gefunden werden/
      );
      assert.equal(scan, 50, 'exakt 50 Scroll-Durchlaeufe');
    });
  });

  test('Ohne ID/Query: erste Zeile geklickt; Lesebereich fehlt -> Throw', async () => {
    await withFakeDom({}, async () => {
      const row = makeHandle();
      const page = makePage({
        waitForSelector: async (sel) => (isRowSel(sel) ? row : null) // Pane fehlt
      });
      const client = new OwaClient('test-realm.invalid');
      client.getPage = async () => page;
      await assert.rejects(
        () => client._locateMeetingInvite({}),
        /Lesebereich der Einladung nicht geladen/
      );
      assert.ok(row._clicks === 1);
    });
  });
});

describe('acceptMeeting: Annehmen-Kaskade', () => {
  test('Direkt-Button "Annehmen" + Bestaetigungsdialog "Antwort senden" -> geklickt, Status verifiziert', async () => {
    await withFakeDom({ querySelectorAllResult: [fakeDocBtn({ text: 'Antwort senden' })] }, async () => {
      const acceptBtn = makeHandle({ attrs: { 'aria-label': 'Annehmen' } });
      const sendRespBtn = makeHandle();
      const page = makePage({
        $: async (sel) => {
          if (isDirectAcceptSel(sel)) return acceptBtn;
          if (isSendResponseTextSel(sel)) return sendRespBtn;
          return null;
        },
        waitForSelector: async () => null
      });
      const readingPane = makeHandle({ text: 'Du nimmst teil — sie nehmen teil' });
      const client = new OwaClient('test-realm.invalid');
      stubLocate(client, page, readingPane);

      const res = await client.acceptMeeting({ query: 'Team-Meeting' });

      assert.equal(res.success, true);
      assert.equal(res.accepted, true);
      assert.equal(res.notification, undefined);
      assert.ok(acceptBtn._clicks === 1);
      assert.ok(sendRespBtn._clicks === 1, 'Antwort-senden wurde bestaetigt');
      assert.match(res.message, /erfolgreich angenommen\. Die Gegenseite wurde benachrichtigt/);
    });
  });

  test('Fallback ueber Button-Scan: englisches "Accept" gefunden, Gruppen-Label uebersprungen', async () => {
    await withFakeDom({ querySelectorAllResult: [] }, async () => {
      const groupBtn = makeHandle({ attrs: { 'aria-label': 'Accept/Decline/Tentative' } });
      const acceptEn = makeHandle({ text: 'Accept' });
      const page = makePage({
        $: async (sel) => (isDirectAcceptSel(sel) ? null : null),
        $$: async (sel) => {
          if (isButtonScanSel(sel)) return [groupBtn, acceptEn];
          if (isMenuItemSel(sel)) return [];
          return [];
        }
      });
      const readingPane = makeHandle({ text: 'Accepted' });
      const client = new OwaClient('test-realm.invalid');
      stubLocate(client, page, readingPane);

      const res = await client.acceptMeeting({ query: 'Q' });

      assert.equal(res.accepted, true);
      assert.ok(groupBtn._clicks === 0, 'Gruppen-Label darf nicht geklickt werden');
      assert.ok(acceptEn._clicks === 1);
      assert.match(res.message, /benachrichtigt/);
    });
  });

  test('Dropdown-Fallback: "Jetzt antworten" oeffnen, Menuitem "Annehmen" waehlen', async () => {
    await withFakeDom({ querySelectorAllResult: [] }, async () => {
      const respondBtn = makeHandle({ text: 'Jetzt antworten' });
      const menuItem = makeHandle({ text: 'Annehmen' });
      const page = makePage({
        $: async () => null,
        $$: async (sel) => {
          if (isButtonScanSel(sel)) return [respondBtn];
          if (isMenuItemSel(sel)) return [menuItem];
          return [];
        }
      });
      const readingPane = makeHandle({ text: 'Accepted' });
      const client = new OwaClient('test-realm.invalid');
      stubLocate(client, page, readingPane);

      const res = await client.acceptMeeting({ query: 'Q' });

      assert.equal(res.accepted, true);
      assert.ok(respondBtn._clicks === 1, 'Respond-Dropdown wurde geoeffnet');
      assert.ok(menuItem._clicks === 1);
    });
  });

  test('Kein Accept-Weg -> ehrlicher Throw', async () => {
    await withFakeDom({ querySelectorAllResult: [] }, async () => {
      const page = makePage({ $: async () => null, $$: async () => [] });
      const readingPane = makeHandle({ text: 'x' });
      const client = new OwaClient('test-realm.invalid');
      stubLocate(client, page, readingPane);
      await assert.rejects(
        () => client.acceptMeeting({ query: 'Q' }),
        /"Annehmen"-Button.*nicht gefunden/
      );
    });
  });

  test('Nur ueber verschwundene Listenzeile verifiziert (kein Statusmarker) -> Meldung-Variante 2', async () => {
    await withFakeDom({ querySelectorAllResult: [] }, async () => {
      const acceptBtn = makeHandle({ attrs: { 'aria-label': 'Annehmen' } });
      const otherRow = makeHandle({ attrs: { 'data-convid': 'other' } });
      const page = makePage({
        $: async (sel) => (isDirectAcceptSel(sel) ? acceptBtn : null),
        $$: async (sel) => (isRowSel(sel) ? [otherRow] : [])
      });
      const readingPane = makeHandle({ text: 'Kein Statusmarker' });
      const client = new OwaClient('test-realm.invalid');
      stubLocate(client, page, readingPane);

      const res = await client.acceptMeeting({ email_id: 'gone-cid', query: 'Q' });

      assert.equal(res.accepted, true);
      assert.equal(res.notification, undefined);
      assert.match(res.message, /aus dem Posteingang entfernt/);
    });
  });

  test('Weder Statusmarker noch verschwunden -> accepted:false + notification + Pruef-Meldung', async () => {
    await withFakeDom({ querySelectorAllResult: [] }, async () => {
      const acceptBtn = makeHandle({ attrs: { 'aria-label': 'Annehmen' } });
      const targetRow = makeHandle({ attrs: { 'data-convid': 'cid-1' } });
      const page = makePage({
        $: async (sel) => (isDirectAcceptSel(sel) ? acceptBtn : null),
        $$: async (sel) => (isRowSel(sel) ? [targetRow] : [])
      });
      const readingPane = makeHandle({ text: 'Offene Einladung' });
      const client = new OwaClient('test-realm.invalid');
      stubLocate(client, page, readingPane);

      const res = await client.acceptMeeting({ email_id: 'cid-1', query: 'Q' });

      assert.equal(res.accepted, false);
      assert.match(res.notification, /nicht eindeutig als "angenommen" verifiziert/);
      assert.match(res.message, /Status in Outlook/);
    });
  });
});

describe('declineMeeting: Absagen-Kaskade', () => {
  test('Direkt "Absagen" + Kommentar: Antwort bearbeiten -> Editor -> Text -> Senden', async () => {
    await withFakeDom({ querySelectorAllResult: [] }, async () => {
      const declineBtn = makeHandle({ attrs: { 'aria-label': 'Absagen' } });
      const editBtn = makeHandle();
      const editor = makeHandle();
      const sendBtn = makeHandle({ attrs: { 'aria-label': 'Senden' } });
      const otherRow = makeHandle({ attrs: { 'data-convid': 'other' } });
      const page = makePage({
        $: async (sel) => {
          if (isDirectDeclineSel(sel)) return declineBtn;
          if (isEditResponseSel(sel)) return editBtn;
          if (isSendenSel(sel)) return sendBtn;
          return null;
        },
        waitForSelector: async (sel) => (isEditorSel(sel) ? editor : null),
        $$: async (sel) => (isRowSel(sel) ? [otherRow] : [])
      });
      const readingPane = makeHandle({ text: 'Abgesagt' });
      const client = new OwaClient('test-realm.invalid');
      stubLocate(client, page, readingPane);
      const injectCalls = [];
      client._injectBodyText = async (p, ed, text) => {
        injectCalls.push({ text });
        return { method: 'cdp-insertText', editorText: text, match: 'exact' };
      };

      const res = await client.declineMeeting({ email_id: 'cid-1', comment: '  Kann nicht teilnehmen.  ' });

      assert.equal(res.success, true);
      assert.equal(res.declined, true);
      assert.ok(editBtn._clicks === 1, 'Antwort-bearbeiten wurde geoeffnet');
      assert.equal(injectCalls.length, 1);
      assert.equal(injectCalls[0].text, 'Kann nicht teilnehmen.', 'Kommentar wird getrimmt injiziert');
      assert.ok(sendBtn._clicks === 1);
      assert.match(res.message, /erfolgreich abgesagt\. Die Gegenseite wurde benachrichtigt/);
    });
  });

  test('Dropdown-Fallback "Absagen" (ohne Kommentar, confirm-Dialog leer) -> declined', async () => {
    await withFakeDom({ querySelectorAllResult: [] }, async () => {
      const respondBtn = makeHandle({ text: 'Jetzt antworten' });
      const declineItem = makeHandle({ text: 'Absagen' });
      const page = makePage({
        $: async () => null,
        $$: async (sel) => {
          if (isButtonScanSel(sel)) return [respondBtn];
          if (isMenuItemSel(sel)) return [declineItem];
          return [];
        }
      });
      const readingPane = makeHandle({ text: 'You declined' });
      const client = new OwaClient('test-realm.invalid');
      stubLocate(client, page, readingPane);

      const res = await client.declineMeeting({ query: 'Q' });

      assert.equal(res.declined, true);
      assert.ok(respondBtn._clicks === 1);
      assert.ok(declineItem._clicks === 1);
      assert.match(res.message, /benachrichtigt/);
    });
  });

  test('Kein Decline-Weg -> ehrlicher Throw', async () => {
    await withFakeDom({ querySelectorAllResult: [] }, async () => {
      const page = makePage({ $: async () => null, $$: async () => [] });
      const readingPane = makeHandle({ text: 'x' });
      const client = new OwaClient('test-realm.invalid');
      stubLocate(client, page, readingPane);
      await assert.rejects(
        () => client.declineMeeting({ query: 'Q' }),
        /"Absagen"-Button.*nicht gefunden/
      );
    });
  });

  test('Button-Scan waehlt Decline, schliesst Accept-/Tentative-/Cancel-Gruppen aus', async () => {
    await withFakeDom({ querySelectorAllResult: [] }, async () => {
      const buttons = [
        makeHandle({ attrs: { 'aria-label': 'Annehmen / Decline meeting' } }),
        makeHandle({ attrs: { 'aria-label': 'Decline tentative response' } }),
        makeHandle({ attrs: { 'aria-label': 'Decline / Cancel meeting' } }),
        makeHandle({ attrs: { 'aria-label': 'Decline meeting' } })
      ];
      const page = makePage({
        $: async () => null,
        $$: async (sel) => isButtonScanSel(sel) ? buttons : []
      });
      const readingPane = makeHandle({ text: 'You declined' });
      const client = new OwaClient('test-realm.invalid');
      stubLocate(client, page, readingPane);

      const result = await client.declineMeeting({ query: 'Q' });

      assert.equal(result.declined, true);
      assert.deepEqual(buttons.map((button) => button._clicks), [0, 0, 0, 1]);
    });
  });

  test('Dropdown filtert Reply/Forward und Accept-Menueintraege vor Decline', async () => {
    await withFakeDom({ querySelectorAllResult: [] }, async () => {
      const buttons = [
        makeHandle({ text: 'Allen antworten' }),
        makeHandle({ text: 'Weiterleiten' }),
        makeHandle({ text: 'Jetzt antworten' })
      ];
      const items = [
        makeHandle({ text: 'Annehmen' }),
        makeHandle({ text: 'Unter Vorbehalt' }),
        makeHandle({ text: 'Absagen' })
      ];
      const page = makePage({
        $: async () => null,
        $$: async (sel) => {
          if (isButtonScanSel(sel)) return buttons;
          if (isMenuItemSel(sel)) return items;
          return [];
        }
      });
      const client = new OwaClient('test-realm.invalid');
      stubLocate(client, page, makeHandle({ text: 'You declined' }));

      const result = await client.declineMeeting({ query: 'Q' });

      assert.equal(result.declined, true);
      assert.deepEqual(buttons.map((button) => button._clicks), [0, 0, 1]);
      assert.deepEqual(items.map((item) => item._clicks), [0, 0, 1]);
    });
  });

  test('Kommentar ohne Compose-Editor -> Throw (kein stillerverlust)', async () => {
    await withFakeDom({ querySelectorAllResult: [] }, async () => {
      const declineBtn = makeHandle({ attrs: { 'aria-label': 'Absagen' } });
      const page = makePage({
        $: async (sel) => (isDirectDeclineSel(sel) ? declineBtn : null),
        waitForSelector: async () => null // Editor fehlt
      });
      const readingPane = makeHandle({ text: 'x' });
      const client = new OwaClient('test-realm.invalid');
      stubLocate(client, page, readingPane);
      await assert.rejects(
        () => client.declineMeeting({ email_id: 'cid-1', comment: 'Spaeter.' }),
        /Compose-Editor für den Ablehnungs-Kommentar konnte nicht gefunden werden/
      );
    });
  });

  test('send_response=false: "Keine Antwort senden" wird geklickt', async () => {
    await withFakeDom({ querySelectorAllResult: [fakeDocBtn({ text: 'Antwort senden' })] }, async () => {
      const declineBtn = makeHandle({ attrs: { 'aria-label': 'Absagen' } });
      const noSendBtn = makeHandle();
      const targetRow = makeHandle({ attrs: { 'data-convid': 'cid-1' } });
      const page = makePage({
        $: async (sel) => {
          if (isDirectDeclineSel(sel)) return declineBtn;
          if (isNoSendSel(sel)) return noSendBtn;
          return null;
        },
        // Zielkonv bleibt sichtbar -> keine Verifikation ueber die Liste
        $$: async (sel) => (isRowSel(sel) ? [targetRow] : [])
      });
      const readingPane = makeHandle({ text: 'Kein Marker' });
      const client = new OwaClient('test-realm.invalid');
      stubLocate(client, page, readingPane);

      const res = await client.declineMeeting({ email_id: 'cid-1', send_response: false });

      assert.equal(res.declined, false, 'kein Statusmarker + Konv noch in der Liste -> nicht verifiziert');
      assert.ok(noSendBtn._clicks === 1, 'Keine-Antwort-senden wurde gewaehlt');
      assert.match(res.notification, /nicht eindeutig/);
    });
  });
});
