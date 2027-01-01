import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { OwaClient } from '../src/owa.js';

// Branch-Luecken (Coverage 2027-01-01): _confirmDestructiveDialog und
// _listAttachmentsInner. Der evaluate-Callback laeuft ECHT in Node gegen ein
// kleines Fake-DOM (globalThis.document), die Methoden selbst werden nicht
// umgeschrieben.

const btn = (over = {}) => {
  const el = {
    innerText: over.text,
    clicked: 0,
    getAttribute(name) {
      if (name === 'aria-label') return over.label === undefined ? null : over.label;
      return null;
    },
    click() { this.clicked++; }
  };
  return el;
};

const dialog = (over = {}) => ({
  innerText: over.text === undefined ? 'Entwurf verwerfen?' : over.text,
  buttons: over.buttons || [],
  querySelectorAll(sel) {
    if (sel.includes('button')) return this.buttons;
    return [];
  }
});

const withDocument = async (dialogs, fn) => {
  const prev = globalThis.document;
  globalThis.document = {
    querySelectorAll(sel) {
      if (sel.includes('dialog')) return dialogs;
      return [];
    }
  };
  try {
    return await fn();
  } finally {
    globalThis.document = prev;
  }
};

const fakePage = () => ({
  async evaluate(fn, arg) { return fn(arg); }
});

describe('_confirmDestructiveDialog: Dialog-Erkennung und Button-Wahl', () => {
  const client = new OwaClient();

  test('kein Dialog im DOM -> false, nichts geklickt', async () => {
    const r = await withDocument([], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, false);
  });

  test('Dialog ohne Trigger-Text wird ignoriert -> false', async () => {
    const b = btn({ text: 'Verwerfen' });
    const d = dialog({ text: 'Hallo Welt', buttons: [b] });
    const r = await withDocument([d], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, false);
    assert.equal(b.clicked, 0);
  });

  test('Dialog mit Text ohne innerText (null) -> false', async () => {
    const d = { innerText: null, querySelectorAll: () => [] };
    const r = await withDocument([d], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, false);
  });

  test('Dialog mit Trigger, aber ohne passenden Button -> false', async () => {
    const d = dialog({ text: 'Wirklich loeschen?', buttons: [btn({ text: 'Zurueck' })] });
    const r = await withDocument([d], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, false);
  });

  test('Bestaetigungs-Button "Verwerfen" wird geklickt -> true', async () => {
    const b = btn({ text: 'Verwerfen' });
    const d = dialog({ text: 'Sicher?', buttons: [b] });
    const r = await withDocument([d], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, true);
    assert.equal(b.clicked, 1);
  });

  test('"Abbrechen" wird trotz Trigger-Wort nie geklickt', async () => {
    const cancel = btn({ text: 'Abbrechen, Verwerfen' });
    const ok = btn({ text: 'OK' });
    const d = dialog({ text: 'Delete?', buttons: [cancel, ok] });
    const r = await withDocument([d], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, true);
    assert.equal(cancel.clicked, 0);
    assert.equal(ok.clicked, 1);
  });

  test('"Cancel" per aria-label wird ausgeschlossen', async () => {
    const cancel = btn({ text: 'Delete', label: 'cancel delete' });
    const d = dialog({ text: 'Discard', buttons: [cancel] });
    const r = await withDocument([d], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, false);
    assert.equal(cancel.clicked, 0);
  });

  test('Button-Erkennung per aria-label (Loeschen) ohne sichtbaren Text', async () => {
    const b = btn({ text: '', label: 'Löschen' });
    const d = dialog({ text: 'Wirklich löschen', buttons: [b] });
    const r = await withDocument([d], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, true);
    assert.equal(b.clicked, 1);
  });

  test('exakter Button "ok" per aria-label wird erkannt', async () => {
    const b = btn({ text: null, label: 'OK' });
    const d = dialog({ text: 'sure?', buttons: [b] });
    const r = await withDocument([d], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, true);
    assert.equal(b.clicked, 1);
  });

  test('"ok" als Teilwort (z.B. "Token") zaehlt NICHT als Bestaetigung', async () => {
    const b = btn({ text: 'Token' });
    const d = dialog({ text: 'sure?', buttons: [b] });
    const r = await withDocument([d], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, false);
  });

  test('bei mehreren Kandidaten gewinnt der kuerzeste Text', async () => {
    const long = btn({ text: 'Endgültig löschen' });
    const short = btn({ text: 'Löschen' });
    const d = dialog({ text: 'Delete', buttons: [long, short] });
    const r = await withDocument([d], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, true);
    assert.equal(short.clicked, 1);
    assert.equal(long.clicked, 0);
  });

  test('Kandidat ohne Text (leerer Text) sortiert als "x" und wird bevorzugt nur bei Gleichstand', async () => {
    const empty = btn({ text: '', label: 'ok' });
    const named = btn({ text: 'OK' });
    const d = dialog({ text: 'sure', buttons: [named, empty] });
    const r = await withDocument([d], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, true);
    // Beide Kandidaten: "ok" (2) vs "" -> "x" (1): der leere Text ist kuerzer.
    assert.equal(empty.clicked, 1);
    assert.equal(named.clicked, 0);
  });

  test('erster Dialog ohne Kandidat, zweiter Dialog mit Kandidat -> zweiter wird geklickt', async () => {
    const noCand = dialog({ text: 'Discard?', buttons: [btn({ text: 'Zurueck' })] });
    const b = btn({ text: 'Verwerfen' });
    const withCand = dialog({ text: 'Sicher?', buttons: [b] });
    const r = await withDocument([noCand, withCand], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, true);
    assert.equal(b.clicked, 1);
  });

  test('Trigger-Woerter discard/delete/sure/sicher jeweils erkannt', async () => {
    for (const word of ['Discard changes', 'Delete item', 'Are you sure', 'Sicher fortfahren']) {
      const b = btn({ text: 'Delete' });
      const d = dialog({ text: word, buttons: [b] });
      const r = await withDocument([d], () => client._confirmDestructiveDialog(fakePage()));
      assert.equal(r, true, word);
    }
  });

  test('Trigger "Löschen" (Umlaut) und "Verwerfen" im Dialogtext erkannt', async () => {
    const b = btn({ text: 'Verwerfen' });
    const d = dialog({ text: 'Nachricht löschen?', buttons: [b] });
    const r = await withDocument([d], () => client._confirmDestructiveDialog(fakePage()));
    assert.equal(r, true);
  });
});

describe('_listAttachmentsInner: Ergebnis-Aufbereitung', () => {
  const mkClient = (scan) => {
    const client = new OwaClient();
    client._openEmailForAttachments = async () => ({ fake: 'page' });
    client._scanAttachments = async () => scan;
    return client;
  };

  test('scan.error -> Fehler wird weitergereicht', async () => {
    const client = mkClient({ error: 'Lesebereich nicht gefunden' });
    await assert.rejects(client._listAttachmentsInner({ index: 2 }), /Lesebereich nicht gefunden/);
  });

  test('Ohne id: target "index:<n>", Hinweis bei 0 Anlagen (chips/inline fehlen)', async () => {
    const client = mkClient({ containerCount: 0 });
    const r = await client._listAttachmentsInner({ index: 3 });
    assert.equal(r.target, 'index:3');
    assert.deepEqual(r.chips, undefined);
    assert.match(r.hint, /Keine Anlagen/);
    assert.equal(r.containerCount, 0);
  });

  test('Mit id: target = id; nur Inline-Bilder zaehlen als Anlage', async () => {
    const client = mkClient({ chips: [], inlineImages: [{ name: 'a.png' }], containerCount: 1 });
    const r = await client._listAttachmentsInner({ id: 'AAMk123' });
    assert.equal(r.target, 'AAMk123');
    assert.match(r.hint, /outlook_save_attachments/);
  });

  test('Nur Chips (inlineImages fehlen) -> Hinweis speichern', async () => {
    const client = mkClient({ chips: [{ name: 'report.pdf' }], containerCount: 1 });
    const r = await client._listAttachmentsInner({ index: 0 });
    assert.equal(r.target, 'index:0');
    assert.match(r.hint, /outlook_save_attachments/);
  });

  test('Chips und Inline leer -> Hinweis "Keine Anlagen"', async () => {
    const client = mkClient({ chips: [], inlineImages: [], containerCount: 0 });
    const r = await client._listAttachmentsInner({});
    assert.match(r.hint, /Keine Anlagen/);
  });
});

const attachmentNode = ({ tag = 'DIV', attrs = {}, text = '', children = [], rect = { width: 120, height: 80 }, parent = null } = {}) => ({
  tagName: tag,
  innerText: text,
  parentElement: parent,
  children,
  getAttribute(name) { return attrs[name] ?? null; },
  querySelectorAll(selector) {
    const selectors = selector.split(',').map((value) => value.trim());
    return children.filter((child) => selectors.some((value) => {
      if (value.includes('aria-label') && value.includes('ttachment')) return /attachment|anlage/i.test(child.getAttribute('aria-label') || '');
      if (value.includes('aria-label') && value.includes('nlagen')) return /anlagen/i.test(child.getAttribute('aria-label') || '');
      if (value.includes('listitem')) return child.getAttribute('role') === 'listitem';
      if (value.includes('option')) return child.getAttribute('role') === 'option';
      if (value.includes('button')) return child.getAttribute('role') === 'button' || child.tagName === 'BUTTON';
      if (value === 'a') return child.tagName === 'A';
      if (value.includes('span[title]')) return child.tagName === 'SPAN' && child.getAttribute('title');
      if (value.includes('div[title]')) return child.tagName === 'DIV' && child.getAttribute('title');
      if (value === 'img') return child.tagName === 'IMG';
      return false;
    }));
  },
  querySelector(selector) {
    if (selector.includes('role="main"') || selector.includes('aria-label="Reading Pane"') || selector.includes('aria-label="Lesebereich"') || selector.includes('ItemPartView')) return this;
    return this.querySelectorAll(selector)[0] || null;
  },
  closest(selector) { return selector.includes('data-convid') ? null : null; },
  getBoundingClientRect() { return rect; }
});

describe('OwaClient._scanAttachments: Container-, Fallback- und Inline-Pfade', () => {
  const scanWithPane = async (pane) => {
    const prev = globalThis.document;
    globalThis.document = { querySelector: () => pane };
    try { return await new OwaClient()._scanAttachments(fakePage()); }
    finally { globalThis.document = prev; }
  };

  test('kein Reading Pane -> strukturierter Fehler', async () => {
    assert.deepEqual(await scanWithPane(null), { error: 'Lesebereich nicht gefunden' });
  });

  test('Attachment-Container akzeptiert typbasierten Dateinamen; Fallback bleibt unnoetig', async () => {
    const chip = attachmentNode({ tag: 'BUTTON', attrs: { 'aria-label': 'Outlook Item' }, text: 'Outlook Item' });
    const container = attachmentNode({ attrs: { 'aria-label': 'Attachments' }, children: [chip] });
    const image = attachmentNode({ tag: 'IMG', attrs: { src: 'blob:abc', alt: 'tiny' }, rect: { width: 99, height: 80 } });
    const pane = attachmentNode({ children: [container, image] });
    const r = await scanWithPane(pane);
    assert.equal(r.containerCount, 1);
    assert.equal(r.chips.length, 1);
    assert.equal(r.chips[0].name, 'Outlook Item');
    assert.deepEqual(r.inlineImages, []);
  });

  test('Container leer laesst strikten Fallback laufen; dedupliziert Namen und erkennt Inline-Bilder', async () => {
    const fallback = attachmentNode({ tag: 'A', attrs: { title: 'report.pdf' } });
    const duplicate = attachmentNode({ tag: 'A', attrs: { title: 'report.pdf' } });
    const blank = attachmentNode({ tag: 'BUTTON', attrs: { 'aria-label': '' } });
    const container = attachmentNode({ attrs: { 'aria-label': 'Attachments' }, children: [] });
    const image = attachmentNode({ tag: 'IMG', attrs: { src: 'data:image/png;base64,AAA', alt: 'img.png' }, rect: { width: 120.5, height: 80.4 } });
    const pane = attachmentNode({ children: [container, fallback, duplicate, blank, image] });
    const r = await scanWithPane(pane);
    assert.equal(r.containerCount, 1);
    assert.deepEqual(r.chips.map((item) => item.name), ['report.pdf']);
    assert.deepEqual(r.inlineImages, [{ srcType: 'data', alt: 'img.png', width: 121, height: 80 }]);
  });

  test('Strict-Fallback lehnt unbekannte Dateinamen ab und zu kleine Bilder werden ignoriert', async () => {
    const noExtension = attachmentNode({ tag: 'BUTTON', attrs: { title: 'Open this item' }, text: 'Open this item' });
    const image = attachmentNode({ tag: 'IMG', attrs: { src: 'data:image/png;base64,AAA', alt: '' }, rect: { width: 100, height: 59 } });
    const pane = attachmentNode({ children: [noExtension, image] });
    const r = await scanWithPane(pane);
    assert.deepEqual(r.chips, []);
    assert.deepEqual(r.inlineImages, []);
  });
});
