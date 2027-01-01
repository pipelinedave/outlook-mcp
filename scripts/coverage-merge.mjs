#!/usr/bin/env node
// Merges Chromium-side (V8 precise coverage) execution counts into a node lcov report.
//
// Why: code inside page.evaluate(() => ...) callbacks runs in the browser, so node's
// coverage shows those lines as never executed. The browser dumps (written by
// tests/integration/browser-coverage.mjs) carry the raw V8 ranges plus the script source.
// A browser function is mapped to a repo file by exact source text (evaluate callbacks
// have no URL). Executed browser lines raise the hit count of the matching lcov DA line.
//
// Usage: node scripts/coverage-merge.mjs --lcov <node.lcov> --browser <dir> --out <merged.lcov> [--root <repo>]
// Prints a summary per file and the total line/branch numbers.
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const args = process.argv.slice(2);
const arg = (name, def) => {
  const i = args.indexOf(name);
  return i >= 0 ? args[i + 1] : def;
};
const root = path.resolve(arg('--root', path.join(path.dirname(fileURLToPath(import.meta.url)), '..')));
const lcovIn = arg('--lcov');
const browserDir = arg('--browser');
const lcovOut = arg('--out');
if (!lcovIn || !browserDir || !lcovOut) {
  console.error('usage: coverage-merge.mjs --lcov <in> --browser <dir> --out <out> [--root <repo>]');
  process.exit(2);
}

// Repo sources that may contain evaluate callbacks (everything shipped, no tests).
const SKIP = new Set(['node_modules', 'coverage', 'coverage-browser', 'tests', '.git']);
function listSources(dir, out = []) {
  for (const ent of fs.readdirSync(dir, { withFileTypes: true })) {
    if (SKIP.has(ent.name) || ent.name.startsWith('.')) continue;
    const p = path.join(dir, ent.name);
    if (ent.isDirectory()) listSources(p, out);
    else if (/\.(m?js|cjs)$/.test(ent.name)) out.push(p);
  }
  return out;
}
const repoFiles = listSources(root).map((abs) => ({
  abs,
  rel: path.relative(root, abs).split(path.sep).join('/'),
  text: fs.readFileSync(abs, 'utf8'),
}));

// Line-start offsets per repo file for offset -> line mapping.
function lineStarts(text) {
  const starts = [0];
  for (let i = 0; i < text.length; i++) if (text.charCodeAt(i) === 10) starts.push(i + 1);
  return starts;
}
function lineOf(starts, off) {
  let lo = 0;
  let hi = starts.length - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (starts[mid] <= off) lo = mid;
    else hi = mid - 1;
  }
  return lo + 1;
}
const repoStarts = new Map(repoFiles.map((f) => [f.rel, lineStarts(f.text)]));

// hits[rel][line] = max browser count seen for that line
const hits = new Map();
function addHit(rel, line, count) {
  if (!hits.has(rel)) hits.set(rel, new Map());
  const m = hits.get(rel);
  m.set(line, Math.max(m.get(line) ?? 0, count));
}

const dumps = fs.existsSync(browserDir)
  ? fs.readdirSync(browserDir).filter((f) => f.endsWith('.json')).map((f) => path.join(browserDir, f))
  : [];
let mappedFns = 0;
let unmappedFns = 0;
for (const file of dumps) {
  const scripts = JSON.parse(fs.readFileSync(file, 'utf8'));
  for (const script of scripts) {
    const src = script.source;
    // Per-character execution count: apply ranges largest-first so nested ranges overwrite.
    const counts = new Int32Array(src.length).fill(-1);
    const ranges = [];
    for (const fn of script.functions) {
      for (const r of fn.ranges) ranges.push(r);
    }
    ranges.sort((a, b) => (b.endOffset - b.startOffset) - (a.endOffset - a.startOffset));
    for (const r of ranges) {
      const end = Math.min(r.endOffset, src.length);
      counts.fill(r.count, r.startOffset, end);
    }
    // Map each function's text onto the repo file that contains it verbatim.
    for (const fn of script.functions) {
      if (!fn.ranges.length) continue;
      const start = fn.ranges[0].startOffset;
      const end = Math.min(fn.ranges[0].endOffset, src.length);
      const text = src.slice(start, end);
      if (text.trim().length < 20) continue;
      let matched = false;
      for (const rf of repoFiles) {
        const base = rf.text.indexOf(text);
        if (base < 0) continue;
        matched = true;
        const starts = repoStarts.get(rf.rel);
        // Line count = count at the first non-blank char of each line (the statement start).
        // Punctuation-only lines (`});`, `}`) are not statements and are skipped.
        const seenLine = new Set();
        for (let i = 0; i < text.length; i++) {
          if (/\s/.test(text[i])) continue;
          const ln = lineOf(starts, base + i);
          if (seenLine.has(ln)) continue;
          seenLine.add(ln);
          const lineText = rf.text.split('\n')[ln - 1] ?? '';
          if (/^[\s})\];,]*$/.test(lineText)) continue;
          const c = counts[start + i];
          if (c < 0) continue;
          addHit(rf.rel, ln, c);
        }
      }
      if (matched) mappedFns++;
      else unmappedFns++;
    }
  }
}

// Rewrite the node lcov: raise DA hit counts, add DA for browser-only code lines.
// Node lcov can contain the same SF several times (child processes). Merge per file first:
// DA = max hit per line across blocks. Output one block per file.
const lcov = fs.readFileSync(lcovIn, 'utf8').split('\n');
const perFile = new Map(); // rel -> Map(line -> hits)
const passthrough = []; // non-DA/LF/LH records for the first block of each file (FN/FNDA/BRDA/...)
let cur = null;
for (const l of lcov) {
  if (l.startsWith('SF:')) cur = l.slice(3);
  else if (cur === null) continue;
  else if (l === 'end_of_record') cur = null;
  else if (l.startsWith('DA:')) {
    const [ln, h] = l.slice(3).split(',');
    if (!perFile.has(cur)) perFile.set(cur, new Map());
    const m = perFile.get(cur);
    m.set(Number(ln), Math.max(m.get(Number(ln)) ?? 0, Number(h)));
  } else if (!l.startsWith('LF:') && !l.startsWith('LH:')) {
    passthrough.push({ rel: cur, line: l });
  }
  if (cur !== null && !perFile.has(cur) && l.startsWith('SF:')) perFile.set(cur, new Map());
}

let browserLinesExecuted = 0;
let browserLinesAdded = 0;
const summary = new Map();
const out = [];
for (const [rel, da] of [...perFile.entries()].sort()) {
  const extra = hits.get(rel);
  if (extra) {
    for (const [ln, c] of extra) {
      if (c > 0) browserLinesExecuted++;
      if (!da.has(ln)) {
        browserLinesAdded++;
        da.set(ln, c);
      } else if (c > (da.get(ln) ?? 0)) {
        da.set(ln, c);
      }
    }
  }
  const lineNums = [...da.keys()].sort((a, b) => a - b);
  const lf = lineNums.length;
  const lh = lineNums.filter((ln) => da.get(ln) > 0).length;
  out.push(`SF:${rel}`);
  for (const ln of lineNums) out.push(`DA:${ln},${da.get(ln)}`);
  for (const p of passthrough) if (p.rel === rel) out.push(p.line);
  out.push(`LF:${lf}`, `LH:${lh}`, 'end_of_record');
  summary.set(rel, { lf, lh });
}
fs.writeFileSync(lcovOut, out.join('\n') + '\n');

// Totals from the merged per-file DA data.
function totals(map) {
  let lf = 0;
  let lh = 0;
  for (const v of map.values()) {
    lf += v.lf;
    lh += v.lh;
  }
  return { lf, lh, pct: lf ? ((lh / lf) * 100).toFixed(2) : '0.00' };
}
const tot = totals(summary);
console.log(`[coverage-merge] dumps=${dumps.length} mappedFns=${mappedFns} unmappedFns=${unmappedFns}`);
for (const [rel, v] of [...summary.entries()].sort()) {
  console.log(`  ${rel}: ${v.lh}/${v.lf} lines`);
}
console.log(`[coverage-merge] browser lines executed=${browserLinesExecuted} added-as-DA=${browserLinesAdded}`);
console.log(`[coverage-merge] TOTAL lines ${tot.lh}/${tot.lf} = ${tot.pct}%`);
