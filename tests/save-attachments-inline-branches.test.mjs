// Cluster B11 (2027-01-02): saveAttachments — Weg-B-Inline-Bilder und
// acceptChip-Guards (src/owa.js 9174-9394). Ziel-Records (gaps-6):
//   - 9216 (beide Seiten): pane-Null-Fall der Chip-Handle-Erhebung
//   - 9224 (rechts): seenEls-Duplikat-Guard in acceptChip
//   - 9226 (rechts): leeres Label -> Ueberspringen
//   - 9230 (beide Seiten): Strict-Ablehnung ('Teams-Meeting' ohne Ext/Typ)
//     vs. Annahme ('report.pdf')
//   - 9338 (beide Seiten): pane-Null im Inline-Extraktor
//   - 9341 (rechts): src null -> ''
//   - 9342/9344: Continue bei fremdem Schema / zu kleinem Rect
//   - 9348-9358: data:- vs. blob:-Pfad; 9354 rechts (blob.type '' -> png)
//   - 9360/9362: Push bei b64 / Catch bei fetch-Fehler
//   - 9371: failed-Eintrag ohne b64 (mit error UND Default 'kein base64')
//   - 9374: Ext-Fallbacks (''->png, 'abc'->png, 'image/###'->png, jpeg->jpg)
//   - 9375: alt-Dateiendung ja/nein
//   - 9380-9381: inlineSkippedReason wenn Chips schon gespeichert haben
//   - 9184/9189: ~-Expansion und Home-Guard-Wurf
// Die evaluate-Callbacks laufen ECHT in Node gegen ein Mini-Fake-DOM
// (globalThis.document/document-Stub), wie Cluster B6/B8/B9.
import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { OwaClient } from '../src/owa.js';

const HOME = os.homedir();

// Einmaliges Zielverzeichnis UNTERHALB von home (Home-Guard 9189).
const mkDest = (tag) => fs.mkdtempSync(path.join(HOME, 'outlook-mcp-b11-' + tag + '-'));

const withDest = async (tag, fn) => {
  const dest = mkDest(tag);
  try { return await fn(dest); } finally { fs.rmSync(dest, { recursive: true, force: true }); }
};

const mkClient = (scan, page) => {
  const client = new OwaClient();
  client._openEmailForAttachments = async () => page;
  client._scanAttachments = async () => scan;
  return client;
};

// Chip-Elemente fuer labelOf(): aria-label/title/innerText werden joined.
const mkChipEl = (ariaLabel) => ({
  getAttribute(name) { return name === 'aria-label' ? ariaLabel : null; },
  innerText: ''
});

// Pane mit steuerbaren querySelectorAll-Antworten:
//   containerSel (enthaelt 'nlagen') -> containers
//   'img'                            -> imgs
//   alles andere (Fallback-Chips)    -> chips
const mkPane = ({ containers = [], chips = [], imgs = [] } = {}) => ({
  querySelectorAll(sel) {
    if (sel.includes('nlagen')) return containers;
    if (sel === 'img') return imgs;
    return chips;
  }
});

const withDocument = async (doc, fn) => {
  const prev = globalThis.document;
  globalThis.document = doc;
  try { return await fn(); } finally { globalThis.document = prev; }
};

// evaluateHandle-Stub: fuehrt die Callback-Funktion ECHT aus (deckt die
// acceptChip-Records), liefert aber einen Handle mit steuerbaren Properties.
const chipHandleRunner = (pane, chipProps = new Map()) => async (fn) => {
  await withDocument({ querySelector: () => pane }, () => fn());
  return {
    getProperties: async () => chipProps,
    dispose: async () => {}
  };
};

describe('saveAttachments: acceptChip-Guards (Fallback-Pfad)', () => {
  test('Duplikat, leeres Label, Nicht-Datei-Label und gueltiges PDF', async () => {
    await withDest('chips', async (dest) => {
      const elDup = mkChipEl('Dokument.pdf');
      const elEmpty = { getAttribute: () => null, innerText: '' };
      const elTeams = mkChipEl('Teams-Meeting');
      const elPdf = mkChipEl('report.pdf');
      // Container-Selektor matcht bewusst NICHTS -> chipRoots leer ->
      // Fallback-Schritt 9238 laeuft strict.
      const pane = mkPane({ chips: [elDup, elDup, elEmpty, elTeams, elPdf] });
      const client = mkClient({ chips: [], inlineImages: [] }, {
        evaluateHandle: chipHandleRunner(pane)
      });
      const r = await client.saveAttachments({ destDir: dest });
      assert.equal(r.success, false);
      assert.equal(r.savedCount, 0);
      assert.deepEqual(r.scanned, { chips: [], inlineImageCount: 0 });
      assert.equal(r.destDir, dest);
    });
  });

  test('Container-Pfad: nicht-leeres Label reicht ohne Dateiendung (Outlook-Item-Karten)', async () => {
    await withDest('container', async (dest) => {
      // Im Anlagen-Container gilt strict=false: jedes nichtleere Label wird
      // akzeptiert (9230-Pruefung wird durch strict=false uebersprungen),
      // danach entfaellt der Fallback (chipRoots.length > 0).
      const elMsg = mkChipEl('Outlook Item');
      const container = { querySelectorAll: () => [elMsg] };
      const pane = mkPane({ containers: [container] });
      const client = mkClient({ chips: [], inlineImages: [] }, {
        evaluateHandle: chipHandleRunner(pane)
      });
      const r = await client.saveAttachments({ destDir: dest });
      assert.equal(r.success, false);
      assert.equal(r.savedCount, 0);
    });
  });

  test('kein Reading Pane: Chip-Erhebung liefert leer, Inline-Pfad ebenfalls leer', async () => {
    await withDest('nopane', async (dest) => {
      // document.querySelector -> null: 9216-wahr (Chips) UND 9338-wahr (Inline)
      const client = mkClient({ chips: [], inlineImages: [{}] }, {
        evaluateHandle: chipHandleRunner(null),
        evaluate: async (fn) => withDocument({ querySelector: () => null }, () => fn())
      });
      const r = await client.saveAttachments({ destDir: dest });
      assert.equal(r.success, false);
      assert.equal(r.savedCount, 0);
      assert.equal(r.failed.length, 0);
      assert.equal(r.inlineSkippedReason, null);
    });
  });
});

describe('saveAttachments: Weg B Inline-Bilder (echter Extraktor)', () => {
  test('blob:-Pfad mit leerem blob.type faellt auf image/png zurueck; fetch-Fehler wird gesammelt', async () => {
    await withDest('inline', async (dest) => {
      const bigRect = { width: 300, height: 200 };
      const smallRect = { width: 50, height: 50 };
      const mkImg = (src, rect = bigRect, alt = null) => ({
        getAttribute(name) {
          if (name === 'src') return src;
          if (name === 'alt') return alt;
          return null;
        },
        getBoundingClientRect: () => rect
      });
      const imgs = [
        mkImg('blob:ok'),                                   // fetch -> type '' -> png
        mkImg('data:image/jpeg;base64,QUJD', bigRect, 'logo.jpg'),
        mkImg('https://example.com/extern.png'),            // fremdes Schema -> continue
        mkImg('blob:ok', smallRect),                        // zu klein -> continue
        mkImg('blob:fail'),                                 // fetch wirft -> Catch
        { getAttribute: () => null, getBoundingClientRect: () => bigRect } // src null -> ''
      ];
      const pane = mkPane({ imgs });
      const prevFetch = globalThis.fetch;
      globalThis.fetch = async (url) => {
        if (url === 'blob:fail') throw new Error('network down');
        return {
          blob: async () => ({
            type: '',
            arrayBuffer: async () => new Uint8Array([65, 66, 67]).buffer
          })
        };
      };
      try {
        const client = mkClient({ chips: [], inlineImages: [{}] }, {
          evaluateHandle: chipHandleRunner(pane),
          evaluate: async (fn) => withDocument({ querySelector: () => pane }, () => fn())
        });
        const r = await client.saveAttachments({ destDir: dest });
        assert.equal(r.success, true);
        assert.equal(r.savedCount, 2);
        assert.equal(r.saved[0].source, 'inline-image');
        assert.match(r.saved[0].file, /inline-bild-1\.png$/);
        assert.match(r.saved[1].file, /logo\.jpg$/); // alt-Endung .jpg wird als Name uebernommen
        assert.equal(fs.readFileSync(r.saved[0].file, 'utf8'), 'ABC');
        assert.equal(r.failed.length, 1);
        assert.equal(r.failed[0].name, 'inline-bild-3');
        assert.match(r.failed[0].error, /network down/);
        assert.equal(r.scanned.inlineImageCount, 1);
      } finally {
        globalThis.fetch = prevFetch;
      }
    });
  });

  test('Nachverarbeitung: Ext-Fallbacks und alt-Endungsregel, Fehler ohne error-Text', async () => {
    await withDest('postproc', async (dest) => {
      const prepared = [
        { b64: 'QUJD', mime: '' },                     // '' -> image/png -> png
        { b64: 'QUJD', mime: 'abc' },                  // kein '/' -> png
        { b64: 'QUJD', mime: 'image/###' },            // Sonderzeichen raus -> png
        { b64: 'QUJD', mime: 'image/jpeg', alt: 'foto.jpg' }, // alt-Endung -> foto.jpg
        { b64: 'QUJD', mime: 'image/png', alt: 'not-an-image' }, // alt ohne Endung -> generisch
        {}                                             // kein b64 -> failed 'kein base64'
      ];
      const client = mkClient({ chips: [], inlineImages: [{}], }, {
        evaluateHandle: chipHandleRunner(mkPane()),
        evaluate: async () => prepared
      });
      const r = await client.saveAttachments({ destDir: dest });
      assert.equal(r.success, true);
      assert.equal(r.savedCount, 5);
      assert.deepEqual(r.saved.map((s) => path.basename(s.file)), [
        'inline-bild-1.png', 'inline-bild-2.png', 'inline-bild-3.png', 'foto.jpg', 'inline-bild-5.png'
      ]);
      assert.equal(r.failed.length, 1);
      assert.equal(r.failed[0].name, 'inline-bild-6');
      assert.equal(r.failed[0].error, 'kein base64');
    });
  });
});

describe('saveAttachments: Inline-Ueberspringen bei erfolgreichen Chips', () => {
  test('inlineSkippedReason gesetzt, wenn Chips schon gespeichert haben', async () => {
    await withDest('skipreason', async (dest) => {
      const pane = mkPane({ chips: [mkChipEl('report.pdf')] });
      const trigger = { click: async () => {} };
      const chipHandle = {
        evaluate: async () => 'foto.pdf',
        scrollIntoViewIfNeeded: async () => {},
        hover: async () => {},
        click: async () => {},
        $: async () => trigger,
        dispose: async () => {}
      };
      const client = mkClient({ chips: [{}], inlineImages: [{}] }, {
        evaluateHandle: chipHandleRunner(pane, new Map([[0, chipHandle]])),
        waitForEvent: async () => ({
          suggestedFilename: () => 'foto.pdf',
          saveAs: async (target) => { fs.writeFileSync(target, 'x'); }
        }),
        keyboard: { press: async () => {} },
        waitForTimeout: async () => {}
      });
      const r = await client.saveAttachments({ destDir: dest });
      assert.equal(r.success, true);
      assert.equal(r.savedCount, 1);
      assert.equal(r.saved[0].source, 'chip-download');
      assert.equal(r.saved[0].sizeBytes, 1);
      assert.equal(r.failed.length, 0);
      assert.match(r.inlineSkippedReason, /Inline-Bilder uebersprungen/);
      assert.deepEqual(r.scanned, { chips: [{}], inlineImageCount: 1 });
    });
  });
});

describe('saveAttachments: destDir-Guards', () => {
  test('destDir ausserhalb von home wird abgelehnt', async () => {
    const client = mkClient({ chips: [], inlineImages: [] }, { evaluateHandle: async () => ({ getProperties: async () => new Map(), dispose: async () => {} }) });
    await assert.rejects(
      client.saveAttachments({ destDir: '/tmp/outlook-mcp-b11-ausserhalb' }),
      /muss innerhalb des Home-Verzeichnisses liegen/
    );
  });

  test('~ wird vor der Home-Pruefung expandiert', async () => {
    const tildeDir = '~/outlook-mcp-b11-tilde';
    const resolved = path.join(HOME, 'outlook-mcp-b11-tilde');
    fs.rmSync(resolved, { recursive: true, force: true });
    try {
      const client = mkClient({ chips: [], inlineImages: [] }, {
        evaluateHandle: async () => ({ getProperties: async () => new Map(), dispose: async () => {} })
      });
      const r = await client.saveAttachments({ destDir: tildeDir });
      assert.equal(r.destDir, resolved);
      assert.equal(r.success, false);
      assert.equal(fs.existsSync(resolved), true);
    } finally {
      fs.rmSync(resolved, { recursive: true, force: true });
    }
  });
});