// Chromium-side JS coverage for the integration tests.
// Wraps a playwright BrowserContext: starts V8 precise coverage (CDP Profiler) on every
// page and, before the context closes, dumps the raw ranges + the script source to
// coverage-browser/<pid>-<n>.json. scripts/coverage-merge.mjs maps these onto repo files
// (page.evaluate callbacks have no URL, so mapping is done by source text) and merges
// the executed lines into the node coverage report.
// Only active when ADPROFILER_BROWSER_COVERAGE_DIR is set; otherwise a no-op.
import fs from 'node:fs';
import path from 'node:path';

let seq = 0;

// Read at call time (not at import time) so the env can be set after module load.
function outDir() {
  return process.env.ADPROFILER_BROWSER_COVERAGE_DIR || '';
}

export function browserCoverageEnabled() {
  return outDir() !== '';
}

async function attach(page, bucket) {
  const cdp = await page.context().newCDPSession(page);
  await cdp.send('Debugger.enable');
  await cdp.send('Profiler.enable');
  await cdp.send('Profiler.startPreciseCoverage', { callCount: true, detailed: true });
  cdp.on('Debugger.scriptParsed', (ev) => {
    // Keep the source text: it is needed to map evaluate callbacks (empty URL) to files.
    bucket.pending.push(
      cdp.send('Debugger.getScriptSource', { scriptId: ev.scriptId })
        .then((r) => { bucket.sources[ev.scriptId] = r.scriptSource; })
        .catch(() => {}),
    );
  });
  bucket.sessions.push(cdp);
}

// Wrap a BrowserContext in place. Returns the same context object.
export function instrumentContext(context) {
  if (!browserCoverageEnabled()) return context;
  const bucket = { sessions: [], sources: {}, pending: [] };
  const attachedPages = new WeakSet();
  const attachPage = async (page) => {
    if (attachedPages.has(page)) return;
    attachedPages.add(page);
    await attach(page, bucket).catch(() => {});
  };
  for (const p of context.pages()) attachPage(p);
  context.on('page', (p) => { attachPage(p); });
  const originalClose = context.close.bind(context);
  context.close = async (...args) => {
    try {
      await dump(bucket);
    } catch (e) {
      process.stderr.write(`[browser-coverage] dump failed: ${e.message}\n`);
    }
    return originalClose(...args);
  };
  return context;
}

async function dump(bucket) {
  const scripts = [];
  for (const cdp of bucket.sessions) {
    const cov = await cdp.send('Profiler.takePreciseCoverage').catch(() => ({ result: [] }));
    for (const s of cov.result) {
      if (s.url !== '') continue; // only evaluate()/setContent scripts: repo code runs via node otherwise
      scripts.push({ scriptId: s.scriptId, functions: s.functions });
    }
  }
  await Promise.all(bucket.pending);
  const out = scripts
    .filter((s) => bucket.sources[s.scriptId] !== undefined)
    .map((s) => ({ source: bucket.sources[s.scriptId], functions: s.functions }));
  if (out.length === 0) return;
  const dir = outDir();
  fs.mkdirSync(dir, { recursive: true });
  seq += 1;
  const file = path.join(dir, `${process.pid}-${seq}.json`);
  fs.writeFileSync(file, JSON.stringify(out));
}
