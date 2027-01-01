#!/usr/bin/env node
// Merges Chromium-side (V8 precise coverage) execution data into a node lcov report.
//
// Why: code inside page.evaluate(() => ...) callbacks runs in the browser, so node's
// coverage shows those lines as never executed. The browser dumps (written by
// tests/integration/helpers/browser-coverage.mjs) carry the raw V8 ranges plus the script source.
// A browser function is mapped to a repo file by exact source text (evaluate callbacks
// have no URL). Executed browser lines raise the hit count of the matching lcov DA line.
//
// Branches (union): V8 block ranges (function ranges[1..]) are branch points too. Each
// browser block is identified by its repo-file offset (stable across dumps and runs), so
// the same block seen in several browser runs is deduplicated and counted with the MAXIMUM
// hit count. Per line, browser blocks are paired ordinally with the node BRDA entries of
// that line (both sides are source-ordered); the pair takes max(node taken, browser count).
// Browser blocks without a node counterpart on that line are added as new BRDA entries.
// Node branches are never lowered. BRF/BRH are recomputed from the merged BRDA data.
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
// brBlocks[rel] = Map(identity "start-end" (repo offsets) -> { line, start, count }) — max per identity
const brBlocks = new Map();
function addBlock(rel, start, end, line, count) {
  if (!brBlocks.has(rel)) brBlocks.set(rel, new Map());
  const m = brBlocks.get(rel);
  const key = `${start}-${end}`;
  const prev = m.get(key);
  if (!prev || count > prev.count) m.set(key, { line, start, count });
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
        // Branch blocks: V8 block ranges below the function range (ranges[0]).
        for (const r of fn.ranges.slice(1)) {
          const rs = r.startOffset - start;
          const re = Math.min(r.endOffset, src.length) - start;
          if (rs < 0 || re > text.length || re <= rs) continue;
          const bStart = base + rs;
          const bEnd = base + re;
          const ln = lineOf(starts, bStart);
          addBlock(rf.rel, bStart, bEnd, ln, r.count);
        }
      }
      if (matched) mappedFns++;
      else unmappedFns++;
    }
  }
}

// Parse node lcov. Same SF can appear several times (child processes): merge per file.
//   DA: line -> max hits; BRDA: "line,block,branch" -> max taken ('-' = 0); FN/FNDA passthrough.
const lcov = fs.readFileSync(lcovIn, 'utf8').split('\n');
const perFile = new Map(); // rel -> { da: Map<line,hits>, br: Map<key,{line,block,branch,taken}>, fn: [] }
let cur = null;
function file(rel) {
  if (!perFile.has(rel)) perFile.set(rel, { da: new Map(), br: new Map(), fn: [], fnda: new Map() });
  return perFile.get(rel);
}
for (const l of lcov) {
  if (l.startsWith('SF:')) {
    cur = l.slice(3);
    file(cur);
  } else if (cur === null) continue;
  else if (l === 'end_of_record') cur = null;
  else if (l.startsWith('DA:')) {
    const [ln, h] = l.slice(3).split(',');
    const m = file(cur).da;
    m.set(Number(ln), Math.max(m.get(Number(ln)) ?? 0, Number(h)));
  } else if (l.startsWith('BRDA:')) {
    const [ln, block, branch, taken] = l.slice(5).split(',');
    const t = taken === '-' ? 0 : Number(taken);
    const key = `${ln},${block},${branch}`;
    const m = file(cur).br;
    const prev = m.get(key);
    m.set(key, { line: Number(ln), block, branch, taken: Math.max(prev?.taken ?? 0, t), seen: true });
  } else if (l.startsWith('FN:') || l.startsWith('FNDA:') || l.startsWith('FNF:') || l.startsWith('FNH:')) {
    // FN/FNDA are kept from the first block only (not merged across processes).
    const f = file(cur);
    if (l.startsWith('FN:') && !f.fn.some((x) => x === l)) f.fn.push(l);
  } else if (!l.startsWith('LF:') && !l.startsWith('LH:') && !l.startsWith('BRF:') && !l.startsWith('BRH:')) {
    // other records (TN, etc.) are ignored
  }
}

let browserLinesExecuted = 0;
let browserLinesAdded = 0;
let browserBlocksTotal = 0;
let browserBlocksExecuted = 0;
let browserBranchesAdded = 0;
let branchesRaised = 0;
const summary = new Map();
const out = [];
for (const [rel, f] of [...perFile.entries()].sort()) {
  const da = f.da;
  // --- lines ---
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
  // --- branches ---
  // Group node BRDA by line (source order = block, branch), browser blocks by line (source order = start).
  const nodeByLine = new Map();
  for (const b of f.br.values()) {
    if (!nodeByLine.has(b.line)) nodeByLine.set(b.line, []);
    nodeByLine.get(b.line).push(b);
  }
  for (const list of nodeByLine.values()) {
    list.sort((a, b) => (Number(a.block) - Number(b.block)) || (Number(a.branch) - Number(b.branch)));
  }
  const blockByLine = new Map();
  for (const blk of brBlocks.get(rel)?.values() ?? []) {
    if (!blockByLine.has(blk.line)) blockByLine.set(blk.line, []);
    blockByLine.get(blk.line).push(blk);
  }
  for (const list of blockByLine.values()) list.sort((a, b) => a.start - b.start);
  const brdaOut = [];
  const lines = new Set([...nodeByLine.keys(), ...blockByLine.keys()]);
  for (const ln of [...lines].sort((a, b) => a - b)) {
    const nodes = nodeByLine.get(ln) ?? [];
    const blocks = blockByLine.get(ln) ?? [];
    blocks.forEach((blk, i) => {
      browserBlocksTotal++;
      if (blk.count > 0) browserBlocksExecuted++;
      if (i < nodes.length) {
        const nb = nodes[i];
        if (blk.count > nb.taken) {
          nb.taken = blk.count;
          branchesRaised++;
        }
      } else {
        // browser-only branch point: new block id beyond the node ids of this line
        browserBranchesAdded++;
        nodes.push({ line: ln, block: String(100 + i), branch: '0', taken: blk.count, seen: true });
      }
    });
    for (const nb of nodes) brdaOut.push(nb);
  }
  // Branch data also for lines where node had none but browser-only blocks exist handled above.
  const brf = brdaOut.length;
  const brh = brdaOut.filter((b) => b.taken > 0).length;

  const lineNums = [...da.keys()].sort((a, b) => a - b);
  const lf = lineNums.length;
  const lh = lineNums.filter((ln) => da.get(ln) > 0).length;
  out.push(`SF:${rel}`);
  for (const fnl of f.fn) out.push(fnl);
  for (const ln of lineNums) out.push(`DA:${ln},${da.get(ln)}`);
  out.push(`LF:${lf}`, `LH:${lh}`);
  for (const b of brdaOut) out.push(`BRDA:${b.line},${b.block},${b.branch},${b.taken}`);
  out.push(`BRF:${brf}`, `BRH:${brh}`, 'end_of_record');
  summary.set(rel, { lf, lh, brf, brh });
}
fs.writeFileSync(lcovOut, out.join('\n') + '\n');

// Totals from the merged per-file data.
function totals(map) {
  let lf = 0;
  let lh = 0;
  let brf = 0;
  let brh = 0;
  for (const v of map.values()) {
    lf += v.lf;
    lh += v.lh;
    brf += v.brf;
    brh += v.brh;
  }
  return {
    lf,
    lh,
    brf,
    brh,
    pct: lf ? ((lh / lf) * 100).toFixed(2) : '0.00',
    brPct: brf ? ((brh / brf) * 100).toFixed(2) : '0.00',
  };
}
const tot = totals(summary);
console.log(`[coverage-merge] dumps=${dumps.length} mappedFns=${mappedFns} unmappedFns=${unmappedFns}`);
for (const [rel, v] of [...summary.entries()].sort()) {
  console.log(`  ${rel}: ${v.lh}/${v.lf} lines, ${v.brh}/${v.brf} branches`);
}
console.log(`[coverage-merge] browser lines executed=${browserLinesExecuted} added-as-DA=${browserLinesAdded}`);
console.log(`[coverage-merge] browser blocks=${browserBlocksTotal} executed=${browserBlocksExecuted} new-branches=${browserBranchesAdded} raised=${branchesRaised}`);
console.log(`[coverage-merge] TOTAL lines ${tot.lh}/${tot.lf} = ${tot.pct}%`);
console.log(`[coverage-merge] TOTAL branches ${tot.brh}/${tot.brf} = ${tot.brPct}%`);
