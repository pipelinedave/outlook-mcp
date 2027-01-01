// Tests for scripts/coverage-merge.mjs: Union of node lcov + Chromium V8 dumps.
// Builds a tiny fake repo (one file) and a fake browser dump, runs the real script.
import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const SCRIPT = path.resolve(here, '../../scripts/coverage-merge.mjs');

// Repo source: line 2 is an evaluate-style function with two branch blocks (if/else).
const SRC = [
  'const a = 1;',
  'export function pick(x) { if (x) { return 1; } else { return 2; } }',
  'const b = 3;',
  ''
].join('\n');
const FN_TEXT = 'function pick(x) { if (x) { return 1; } else { return 2; } }';

function mkTmp() {
  return fs.mkdtempSync(path.join(process.env.TMPDIR || '/tmp', 'covmerge-'));
}

// Creates repo/src/mod.js + browser dump dir + node lcov; returns paths.
function fixture({ nodeLcov, dumps }) {
  const root = mkTmp();
  fs.mkdirSync(path.join(root, 'src'));
  fs.writeFileSync(path.join(root, 'src', 'mod.js'), SRC);
  const browser = path.join(root, 'browser');
  fs.mkdirSync(browser);
  dumps.forEach((scripts, i) => {
    fs.writeFileSync(path.join(browser, `d${i}.json`), JSON.stringify(scripts));
  });
  const lcov = path.join(root, 'node.lcov');
  fs.writeFileSync(lcov, nodeLcov);
  const out = path.join(root, 'merged.lcov');
  return { root, browser, lcov, out };
}

// Browser script: function text at offset 0, block ranges for the if-branch and else-branch.
function browserScript({ ifCount, elseCount, fnCount = 1 }) {
  const start = SRC.indexOf(FN_TEXT);
  const ifStart = start + FN_TEXT.indexOf('return 1;');
  const elseStart = start + FN_TEXT.indexOf('return 2;');
  return {
    source: SRC.slice(start, start + FN_TEXT.length),
    functions: [{
      functionName: 'pick',
      ranges: [
        { startOffset: 0, endOffset: FN_TEXT.length, count: fnCount },
        { startOffset: ifStart - start, endOffset: ifStart - start + 'return 1;'.length, count: ifCount },
        { startOffset: elseStart - start, endOffset: elseStart - start + 'return 2;'.length, count: elseCount },
      ],
    }],
  };
}

function run(f) {
  execFileSync(process.execPath, [SCRIPT, '--lcov', f.lcov, '--browser', f.browser, '--out', f.out, '--root', f.root], { stdio: 'pipe' });
  return fs.readFileSync(f.out, 'utf8').split('\n');
}

const nodeBase = (brdaLines, daLines = ['DA:2,0']) => [
  'SF:src/mod.js',
  'FN:2,pick',
  'FNDA:0,pick',
  'FNF:1',
  'FNH:0',
  ...daLines,
  'LF:1',
  'LH:0',
  ...brdaLines,
  `BRF:${brdaLines.length}`,
  `BRH:${brdaLines.filter((l) => !l.endsWith(',0') && !l.endsWith(',-')).length}`,
  'end_of_record',
  ''
].join('\n');

describe('coverage-merge: Branch-Union', () => {
  test('Browser-Branch-Block, den Node nicht sieht, wird als BRDA übernommen und gezählt', () => {
    // Node: both branches at line 2 recorded as not taken.
    const f = fixture({
      nodeLcov: nodeBase(['BRDA:2,0,0,0', 'BRDA:2,0,1,0']),
      dumps: [[browserScript({ ifCount: 3, elseCount: 0 })]],
    });
    const lines = run(f);
    assert.ok(lines.includes('BRDA:2,0,0,3'), `if-branch raised to 3: ${lines.join('|')}`);
    assert.ok(lines.includes('BRDA:2,0,1,0'), 'else-branch stays 0 (not executed anywhere)');
    assert.ok(lines.includes('BRF:2'));
    assert.ok(lines.includes('BRH:1'));
  });

  test('Maximum pro Branch-Block über mehrere Browser-Dumps (Dedup per Repo-Offset)', () => {
    const f = fixture({
      nodeLcov: nodeBase(['BRDA:2,0,0,0', 'BRDA:2,0,1,0']),
      dumps: [
        [browserScript({ ifCount: 2, elseCount: 0 })],
        [browserScript({ ifCount: 0, elseCount: 5 })],
      ],
    });
    const lines = run(f);
    assert.ok(lines.includes('BRDA:2,0,0,2'));
    assert.ok(lines.includes('BRDA:2,0,1,5'));
    assert.ok(lines.includes('BRF:2'));
    assert.ok(lines.includes('BRH:2'));
  });

  test('Node-Branch wird nie herabgesetzt, wenn der Browser 0 meldet', () => {
    const f = fixture({
      nodeLcov: nodeBase(['BRDA:2,0,0,4', 'BRDA:2,0,1,0']),
      dumps: [[browserScript({ ifCount: 0, elseCount: 0 })]],
    });
    const lines = run(f);
    assert.ok(lines.includes('BRDA:2,0,0,4'), 'node count 4 kept');
  });

  test('Browser-only Branch ohne Node-Gegenstück wird als neuer BRDA-Eintrag ergänzt', () => {
    // Node has no BRDA at all for line 2.
    const f = fixture({
      nodeLcov: nodeBase([]),
      dumps: [[browserScript({ ifCount: 1, elseCount: 0 })]],
    });
    const lines = run(f);
    const brda = lines.filter((l) => l.startsWith('BRDA:2,'));
    assert.equal(brda.length, 2, `two browser blocks added: ${brda.join('|')}`);
    assert.ok(brda.some((l) => l.endsWith(',1')), 'executed block counts 1');
    assert.ok(lines.includes('BRF:2'));
    assert.ok(lines.includes('BRH:1'));
  });

  test('Zeilen-DA wird ebenfalls aus dem Browser angehoben und LF/LH neu berechnet', () => {
    const f = fixture({
      nodeLcov: nodeBase([], ['DA:2,0']),
      dumps: [[browserScript({ ifCount: 1, elseCount: 0 })]],
    });
    const lines = run(f);
    assert.ok(lines.includes('DA:2,1'));
    assert.ok(lines.includes('LF:1'));
    assert.ok(lines.includes('LH:1'));
  });

  test('ohne Browser-Dumps bleibt die Node-Branch-Summe unverändert', () => {
    const f = fixture({
      nodeLcov: nodeBase(['BRDA:2,0,0,1', 'BRDA:2,0,1,0']),
      dumps: [],
    });
    const lines = run(f);
    assert.ok(lines.includes('BRDA:2,0,0,1'));
    assert.ok(lines.includes('BRDA:2,0,1,0'));
    assert.ok(lines.includes('BRF:2'));
    assert.ok(lines.includes('BRH:1'));
  });
});
