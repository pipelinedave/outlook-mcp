import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { sanitizeFilename } from '../src/owa.js';

// Branch-Abdeckung fuer sanitizeFilename (Anhang-Dateinamen, Pfad-Sicherheit).
describe('sanitizeFilename: Zeichen und Leerraum', () => {
  test('Pfad-/Sonderzeichen werden durch _ ersetzt', () => {
    assert.equal(sanitizeFilename('a/b\\c:d*e?f"g<h>i|j'), 'a_b_c_d_e_f_g_h_i_j');
  });

  test('Zeilenumbruch und Tab werden zu _ (zusammengefasst)', () => {
    assert.equal(sanitizeFilename('a\r\nb\tc'), 'a_b_c');
  });

  test('mehrfacher Whitespace wird zu einem Leerzeichen, Ränder getrimmt', () => {
    assert.equal(sanitizeFilename('  Bericht   Q4  .pdf  '), 'Bericht Q4 .pdf');
  });
});

describe('sanitizeFilename: leere Eingaben', () => {
  test('leer / null / undefined -> "anhang"', () => {
    assert.equal(sanitizeFilename(''), 'anhang');
    assert.equal(sanitizeFilename(null), 'anhang');
    assert.equal(sanitizeFilename(undefined), 'anhang');
  });

  test('nur Leerzeichen -> "anhang"', () => {
    assert.equal(sanitizeFilename('      '), 'anhang');
  });

  test('Whitespace mit Zeilenumbruch/Tab ist nach dem Ersetzen nicht leer -> "_"', () => {
    // \n und \t werden zu "_" ersetzt, bevor der Leer-Default greift.
    assert.equal(sanitizeFilename('   \n\t  '), '_');
  });

  test('nur Sonderzeichen wird zu "_" (nicht leer, daher kein Default)', () => {
    assert.equal(sanitizeFilename('///'), '_');
  });
});

describe('sanitizeFilename: Laengenbegrenzung (120)', () => {
  test('kurzer Name bleibt unveraendert', () => {
    assert.equal(sanitizeFilename('kurz.pdf'), 'kurz.pdf');
  });

  test('langer Name mit Extension: gekuerzt auf 120, Extension bleibt erhalten', () => {
    const base = 'a'.repeat(200);
    const out = sanitizeFilename(base + '.pdf');
    assert.equal(out.length, 120);
    assert.ok(out.endsWith('.pdf'));
  });

  test('langer Name ohne Extension: auf 120 gekuerzt', () => {
    const out = sanitizeFilename('b'.repeat(200));
    assert.equal(out.length, 120);
    assert.ok(/^b+$/.test(out));
  });

  test('Kuerzung trimmt Leerzeichen vor der Extension', () => {
    // 119 Zeichen + Leerzeichen + ".pdf": nach dem Schnitt endet der Stamm auf Leerraum.
    const stem = 'x'.repeat(115) + '   ';
    const out = sanitizeFilename(stem + 'yyyy.pdf');
    assert.ok(out.endsWith('.pdf'));
    assert.ok(!/\s\.pdf$/.test(out), 'kein Leerzeichen direkt vor der Extension');
  });
});
