import { test, describe, beforeEach, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { chromium } from 'playwright-core';
import { browserManager } from '../src/browser.js';
import { config } from '../src/config.js';
import {
  loadSignatureTemplates,
  loadSignatureTemplate,
  resetSignatureTemplatesCacheForTest,
  signatureFingerprintMarkers,
  bodyHasSignature
} from '../src/signatureTemplates.js';
import {
  withRealmLock,
  realmQueueSize,
  resetRealmLocksForTest
} from '../src/realm-lock.js';

function makeFakeContext({ pages = [], url = 'https://outlook.office.com/mail/', closed = false, closeThrows = false } = {}) {
  let closeCalls = 0;
  let newPageCalls = 0;
  const gotoCalls = [];
  const makePage = (pageUrl) => ({
    isClosed: () => closed,
    url: () => (typeof pageUrl === 'function' ? pageUrl() : pageUrl),
    goto: async (u, opts) => {
      gotoCalls.push({ url: u, opts });
    }
  });
  const initialPages = pages.map((p) => (typeof p === 'string' ? makePage(p) : p));
  return {
    get closeCalls() { return closeCalls; },
    get newPageCalls() { return newPageCalls; },
    gotoCalls,
    pages: () => initialPages,
    newPage: async () => {
      newPageCalls++;
      return makePage(url);
    },
    close: async () => {
      closeCalls++;
      if (closeThrows) throw new Error('close boom');
    }
  };
}

describe('src/config.js', () => {
  const origEnv = {};
  const keys = ['OUTLOOK_MCP_CHROME_PATH', 'OUTLOOK_MCP_PROFILE_DIR', 'OUTLOOK_MCP_REALM', 'OUTLOOK_MCP_HEADLESS'];

  beforeEach(() => {
    for (const k of keys) origEnv[k] = process.env[k];
  });

  afterEach(() => {
    for (const k of keys) {
      if (origEnv[k] === undefined) delete process.env[k];
      else process.env[k] = origEnv[k];
    }
  });

  test('chromePath getter prefers OUTLOOK_MCP_CHROME_PATH over detected path', () => {
    process.env.OUTLOOK_MCP_CHROME_PATH = '/custom/path/to/chrome';
    assert.equal(config.chromePath, '/custom/path/to/chrome');
    delete process.env.OUTLOOK_MCP_CHROME_PATH;
    const fallback = config.chromePath;
    assert.ok(fallback === undefined || typeof fallback === 'string');
  });

  test('getProfileDirForRealm keeps base dir for default or falsy realm and suffixes custom realms safely', () => {
    process.env.OUTLOOK_MCP_PROFILE_DIR = '/tmp/test-outlook-prof';
    process.env.OUTLOOK_MCP_REALM = 'd-velop.de';
    assert.equal(config.getProfileDirForRealm(null), '/tmp/test-outlook-prof');
    assert.equal(config.getProfileDirForRealm(''), '/tmp/test-outlook-prof');
    assert.equal(config.getProfileDirForRealm('d-velop.de'), '/tmp/test-outlook-prof');
    assert.equal(config.getProfileDirForRealm('adesso.de'), '/tmp/test-outlook-prof-adesso.de');
    assert.equal(config.getProfileDirForRealm('tenant/with spaces@!'), '/tmp/test-outlook-prof-tenant_with_spaces__');
    // Explicit defaultRealm override
    assert.equal(config.getProfileDirForRealm('adesso.de', 'adesso.de'), '/tmp/test-outlook-prof');
    assert.equal(config.getProfileDirForRealm('d-velop.de', 'adesso.de'), '/tmp/test-outlook-prof-d-velop.de');
  });

  test('getProfileDirForRealm falls back to ~/.outlook-browser-profile when env unset', () => {
    delete process.env.OUTLOOK_MCP_PROFILE_DIR;
    delete process.env.OUTLOOK_MCP_REALM;
    const expectedBase = path.join(os.homedir(), '.outlook-browser-profile');
    assert.equal(config.getProfileDirForRealm('d-velop.de'), expectedBase);
    assert.equal(config.getProfileDirForRealm('other.example'), `${expectedBase}-other.example`);
  });

  test('dynamic re-import covers defaultHeadless=false/0 and missing chrome warning', async () => {
    process.env.OUTLOOK_MCP_HEADLESS = 'false';
    process.env.OUTLOOK_MCP_REALM = 'custom.realm';
    process.env.OUTLOOK_MCP_CHROME_PATH = '/fake/chrome';
    const mod1 = await import(`../src/config.js?t=${Date.now()}-1`);
    assert.equal(mod1.config.defaultHeadless, false);
    assert.equal(mod1.config.defaultRealm, 'custom.realm');
    assert.equal(mod1.config.chromePath, '/fake/chrome');

    process.env.OUTLOOK_MCP_HEADLESS = '0';
    const mod2 = await import(`../src/config.js?t=${Date.now()}-2`);
    assert.equal(mod2.config.defaultHeadless, false);

    delete process.env.OUTLOOK_MCP_HEADLESS;
    const mod3 = await import(`../src/config.js?t=${Date.now()}-3`);
    assert.equal(mod3.config.defaultHeadless, true);

    // Trigger detectChromePath() returning null + console.warn branch
    delete process.env.OUTLOOK_MCP_CHROME_PATH;
    const origExists = fs.existsSync;
    const origWarn = console.warn;
    const warnings = [];
    fs.existsSync = () => false;
    console.warn = (...a) => warnings.push(a.join(' '));
    try {
      const mod4 = await import(`../src/config.js?t=${Date.now()}-4`);
      assert.equal(mod4.config.chromePath, undefined);
      assert.ok(warnings.some((w) => w.includes('OUTLOOK_MCP_CHROME_PATH')));
    } finally {
      fs.existsSync = origExists;
      console.warn = origWarn;
    }
  });
});

describe('src/signatureTemplates.js', () => {
  afterEach(() => {
    resetSignatureTemplatesCacheForTest();
  });

  test('loadSignatureTemplates caches result and handles invalid JSON / non-object', () => {
    resetSignatureTemplatesCacheForTest();
    const first = loadSignatureTemplates();
    assert.equal(typeof first, 'object');
    const second = loadSignatureTemplates();
    assert.strictEqual(first, second);

    // Error reading file -> {}
    resetSignatureTemplatesCacheForTest();
    const origRead = fs.readFileSync;
    fs.readFileSync = () => { throw new Error('ENOENT'); };
    try {
      assert.deepEqual(loadSignatureTemplates(), {});
    } finally {
      fs.readFileSync = origRead;
    }

    // Non-object JSON -> {}
    resetSignatureTemplatesCacheForTest();
    fs.readFileSync = () => '"not-an-object"';
    try {
      assert.deepEqual(loadSignatureTemplates(), {});
    } finally {
      fs.readFileSync = origRead;
    }
  });

  test('loadSignatureTemplate matches case-insensitively and returns null for empty/unknown', () => {
    assert.equal(loadSignatureTemplate(null), null);
    assert.equal(loadSignatureTemplate(''), null);
    assert.equal(loadSignatureTemplate('nonexistent-realm.invalid'), null);
    const all = loadSignatureTemplates();
    const keys = Object.keys(all);
    if (keys.length > 0) {
      assert.deepEqual(loadSignatureTemplate(keys[0].toUpperCase()), all[keys[0]]);
    }
  });

  test('signatureFingerprintMarkers extracts mailbox, mailto, and non-microsoft domains', () => {
    assert.deepEqual(signatureFingerprintMarkers(null), []);
    assert.deepEqual(signatureFingerprintMarkers({}), []);
    const markers = signatureFingerprintMarkers({
      mailbox: 'User.Name@Example.DE',
      html: '<a href="mailto:Alt.User@Company.Org">mail</a> <a href="https://www.company.org/info">site</a> <a href="https://go.microsoft.com/fwlink">ms</a> <a href="https://aka.ms/test">aka</a> <a href="https://support.office.com/help">sup</a> <a href="http://ab">short</a>'
    });
    assert.ok(markers.includes('user.name@example.de'));
    assert.ok(markers.includes('alt.user@company.org'));
    assert.ok(markers.includes('www.company.org'));
    assert.ok(!markers.includes('go.microsoft.com'));
    assert.ok(!markers.includes('aka.ms'));
    assert.ok(!markers.includes('support.office.com'));
    assert.ok(!markers.includes('ab'));
  });

  test('bodyHasSignature handles null template, empty markers, empty body, NFC and entities', () => {
    assert.equal(bodyHasSignature('hello', null), null);
    assert.equal(bodyHasSignature('hello', { html: '' }), null);
    assert.equal(bodyHasSignature('hello', { html: '<p>no links or mailbox</p>' }), null);

    const tpl = {
      mailbox: 'user@example.de',
      html: '<a href="https://www.example.de">Example</a>'
    };
    assert.equal(bodyHasSignature('', tpl), false);
    assert.equal(bodyHasSignature('   &nbsp;  ', tpl), false);
    assert.equal(bodyHasSignature('Hallo&nbsp;Welt\nwww.example.de', tpl), true);
    assert.equal(bodyHasSignature('Gruesse &amp; user@example.de', tpl), true);
    assert.equal(bodyHasSignature('Nur normaler Text ohne Marker', tpl), false);
  });
});

describe('src/realm-lock.js edge branches', () => {
  beforeEach(() => resetRealmLocksForTest());
  afterEach(() => resetRealmLocksForTest());

  test('handles null/empty realm as default and does not block after rejection', async () => {
    assert.equal(realmQueueSize(null), 0);
    assert.equal(realmQueueSize(''), 0);

    let releaseFirst;
    const firstStarted = new Promise((res) => {
      withRealmLock(null, async () => {
        res();
        await new Promise((r) => { releaseFirst = r; });
        throw new Error('first failed');
      }).catch(() => {});
    });
    await firstStarted;
    assert.equal(realmQueueSize(''), 1);

    const secondPromise = withRealmLock('', async () => 'recovered');
    releaseFirst();
    const res = await secondPromise;
    assert.equal(res, 'recovered');
    // Allow tail cleanup microtask to run
    await new Promise((r) => setTimeout(r, 10));
    assert.equal(realmQueueSize('default'), 0);
  });
});

describe('src/browser.js BrowserManager', () => {
  let tmpBase;
  let origLaunch;
  let origProfileDir;
  let origChromePath;

  beforeEach(() => {
    tmpBase = fs.mkdtempSync(path.join(os.tmpdir(), 'outlook-mcp-browser-test-'));
    origProfileDir = process.env.OUTLOOK_MCP_PROFILE_DIR;
    origChromePath = process.env.OUTLOOK_MCP_CHROME_PATH;
    process.env.OUTLOOK_MCP_PROFILE_DIR = path.join(tmpBase, 'profile');
    process.env.OUTLOOK_MCP_CHROME_PATH = '/fake/chromium';
    origLaunch = chromium.launchPersistentContext;
    browserManager.resetForTest();
  });

  afterEach(() => {
    chromium.launchPersistentContext = origLaunch;
    browserManager.resetForTest();
    if (origProfileDir === undefined) delete process.env.OUTLOOK_MCP_PROFILE_DIR;
    else process.env.OUTLOOK_MCP_PROFILE_DIR = origProfileDir;
    if (origChromePath === undefined) delete process.env.OUTLOOK_MCP_CHROME_PATH;
    else process.env.OUTLOOK_MCP_CHROME_PATH = origChromePath;
    fs.rmSync(tmpBase, { recursive: true, force: true });
  });

  test('getters return null/defaults when empty and reflect stored entries', () => {
    assert.equal(browserManager.getContext('r1'), null);
    assert.equal(browserManager.getPage('r1'), null);
    assert.equal(browserManager.context, null);
    assert.equal(browserManager.page, null);
    assert.equal(browserManager.currentRealm, config.defaultRealm);
    assert.equal(browserManager.isHeadless, true);

    const ctx = makeFakeContext();
    const pg = { url: () => 'https://outlook.office.com/mail/', isClosed: () => false };
    browserManager.browsers.set(config.defaultRealm, {
      context: ctx,
      page: pg,
      isHeadless: false,
      lastUsed: 1000
    });
    assert.strictEqual(browserManager.context, ctx);
    assert.strictEqual(browserManager.page, pg);
    assert.equal(browserManager.isHeadless, false);
    assert.ok(browserManager.browsers.get(config.defaultRealm).lastUsed > 1000);
  });

  test('ensureContext launches persistent context, cleans stale files, reuses healthy page, and creates newPage when empty', async () => {
    const launchCalls = [];
    const ctx1 = makeFakeContext({ pages: ['https://outlook.office.com/mail/inbox'] });
    const ctx2 = makeFakeContext({ pages: [], url: 'https://outlook.office.com/mail/' });

    chromium.launchPersistentContext = async (dir, opts) => {
      launchCalls.push({ dir, opts });
      return launchCalls.length === 1 ? ctx1 : ctx2;
    };

    // Pre-create stale lock files for realm-a
    const profA = config.getProfileDirForRealm('realm-a.test');
    fs.mkdirSync(profA, { recursive: true });
    for (const relic of ['SingletonLock', 'DevToolsActivePort', 'lockfile']) {
      fs.writeFileSync(path.join(profA, relic), 'stale');
    }

    const r1 = await browserManager.ensureContext(true, 'realm-a.test');
    assert.strictEqual(r1.context, ctx1);
    assert.equal(fs.existsSync(path.join(profA, 'SingletonLock')), false);
    assert.equal(fs.existsSync(path.join(profA, 'DevToolsActivePort')), false);
    assert.equal(fs.existsSync(path.join(profA, 'lockfile')), false);

    // Calling again reuses existing healthy page (no second launch)
    const r1Again = await browserManager.ensureContext(true, 'realm-a.test');
    assert.strictEqual(r1Again.context, ctx1);
    assert.equal(launchCalls.length, 1);

    // Realm-b launches with pages=[] -> calls context.newPage()
    const r2 = await browserManager.ensureContext(false, 'realm-b.test');
    assert.strictEqual(r2.context, ctx2);
    assert.equal(ctx2.newPageCalls, 1);
    assert.equal(launchCalls.length, 2);
    assert.equal(launchCalls[1].opts.headless, false);
    assert.equal(launchCalls[1].opts.env.WAYLAND_DISPLAY, 'wayland-0');
    assert.ok(launchCalls[1].opts.env.PULSE_SERVER);

    // Visible realm-b stays visible even if headless=true is requested
    const r2KeepVisible = await browserManager.ensureContext(true, 'realm-b.test');
    assert.strictEqual(r2KeepVisible.context, ctx2);
    assert.equal(launchCalls.length, 2);
  });

  test('ensureContext restarts headless context when visible window is requested', async () => {
    const ctxHeadless = makeFakeContext({ pages: ['https://outlook.office.com/mail/'] });
    const ctxVisible = makeFakeContext({ pages: ['https://outlook.office.com/mail/'] });
    let count = 0;
    chromium.launchPersistentContext = async () => (++count === 1 ? ctxHeadless : ctxVisible);

    await browserManager.ensureContext(true, 'upgrade.test');
    const upgraded = await browserManager.ensureContext(false, 'upgrade.test');
    assert.equal(ctxHeadless.closeCalls, 1);
    assert.strictEqual(upgraded.context, ctxVisible);
    assert.equal(browserManager.browsers.get('upgrade.test').isHeadless, false);
  });

  test('ensureContext detects logged-out URLs and broken page objects and relaunches', async () => {
    const loggedOutUrls = [
      'https://login.microsoftonline.com/common/oauth2',
      'https://login.live.com/login.srf',
      'https://outlook.office.com/error/login',
      'about:blank',
      'https://outlook.office.com/mail/error'
    ];
    for (let i = 0; i < loggedOutUrls.length; i++) {
      const realm = `lo-${i}.test`;
      const badCtx = makeFakeContext({ pages: [loggedOutUrls[i]] });
      const freshCtx = makeFakeContext({ pages: ['https://outlook.office.com/mail/'] });
      browserManager.browsers.set(realm, {
        context: badCtx,
        page: badCtx.pages()[0],
        isHeadless: true,
        lastUsed: Date.now()
      });
      chromium.launchPersistentContext = async () => freshCtx;
      const res = await browserManager.ensureContext(true, realm);
      assert.equal(badCtx.closeCalls, 1, `should close logged-out url ${loggedOutUrls[i]}`);
      assert.strictEqual(res.context, freshCtx);
    }

    // Broken page.url() throwing exception -> delete & relaunch
    const throwingCtx = makeFakeContext();
    const throwingPage = {
      isClosed: () => false,
      url: () => { throw new Error('page crashed'); }
    };
    const recoveredCtx = makeFakeContext({ pages: ['https://outlook.office.com/mail/'] });
    browserManager.browsers.set('crash.test', {
      context: throwingCtx,
      page: throwingPage,
      isHeadless: true,
      lastUsed: Date.now()
    });
    chromium.launchPersistentContext = async () => recoveredCtx;
    const res = await browserManager.ensureContext(true, 'crash.test');
    assert.strictEqual(res.context, recoveredCtx);
  });

  test('ensureContext throws clear error when chromePath is missing', async () => {
    const origDesc = Object.getOwnPropertyDescriptor(config, 'chromePath');
    Object.defineProperty(config, 'chromePath', { get: () => undefined, configurable: true });
    try {
      await assert.rejects(
        () => browserManager.ensureContext(true, 'nochrome.test'),
        /Kein Chrome\/Chromium\/Edge gefunden/
      );
    } finally {
      Object.defineProperty(config, 'chromePath', origDesc);
    }
  });

  test('ensureContext retries launch once and throws after 2 failures', async () => {
    let attempts = 0;
    const okCtx = makeFakeContext({ pages: ['https://outlook.office.com/mail/'] });
    chromium.launchPersistentContext = async () => {
      attempts++;
      if (attempts === 1) throw new Error('transient lock');
      return okCtx;
    };
    const res = await browserManager.ensureContext(true, 'retry-ok.test');
    assert.equal(attempts, 2);
    assert.strictEqual(res.context, okCtx);

    // Fail both attempts
    let failAttempts = 0;
    chromium.launchPersistentContext = async () => {
      failAttempts++;
      throw new Error('permanent crash');
    };
    await assert.rejects(
      () => browserManager.ensureContext(true, 'retry-fail.test'),
      /Browser-Start fehlgeschlagen.*permanent crash/
    );
    assert.equal(failAttempts, 2);
  });

  test('openLoginWindow closes existing realm, opens visible context, and navigates with/without realm', async () => {
    const oldCtx = makeFakeContext({ pages: ['https://outlook.office.com/mail/'] });
    const newCtx = makeFakeContext({ pages: ['about:blank'] });
    browserManager.browsers.set('login.test', {
      context: oldCtx,
      page: oldCtx.pages()[0],
      isHeadless: true,
      lastUsed: Date.now()
    });
    chromium.launchPersistentContext = async () => newCtx;

    await browserManager.openLoginWindow('login.test');
    assert.equal(oldCtx.closeCalls, 1);
    assert.equal(newCtx.gotoCalls.length, 1);
    assert.equal(newCtx.gotoCalls[0].url, 'https://outlook.office.com/mail/?realm=login.test');

    // Without realm (empty string)
    const noRealmCtx = makeFakeContext({ pages: ['about:blank'] });
    chromium.launchPersistentContext = async () => noRealmCtx;
    await browserManager.openLoginWindow('');
    assert.equal(noRealmCtx.gotoCalls[0].url, 'https://outlook.office.com/mail/');
  });

  test('close closes single realm or all realms and swallows close errors', async () => {
    const c1 = makeFakeContext({ closeThrows: true });
    const c2 = makeFakeContext();
    browserManager.browsers.set('r1', { context: c1, page: null, isHeadless: true, lastUsed: Date.now() });
    browserManager.browsers.set('r2', { context: c2, page: null, isHeadless: true, lastUsed: Date.now() });

    await browserManager.close('r1');
    assert.equal(c1.closeCalls, 1);
    assert.equal(browserManager.browsers.has('r1'), false);
    assert.equal(browserManager.browsers.has('r2'), true);

    // Close nonexistent realm is a no-op
    await browserManager.close('missing');

    // Close all
    const c3 = makeFakeContext({ closeThrows: true });
    browserManager.browsers.set('r3', { context: c3, page: null, isHeadless: true, lastUsed: Date.now() });
    await browserManager.close();
    assert.equal(c2.closeCalls, 1);
    assert.equal(c3.closeCalls, 1);
    assert.equal(browserManager.browsers.size, 0);
  });

  test('reapIdle closes only expired contexts and ignores close errors', async () => {
    const oldCtx = makeFakeContext({ closeThrows: true });
    const freshCtx = makeFakeContext();
    const now = Date.now();
    browserManager.browsers.set('old.realm', { context: oldCtx, page: null, isHeadless: true, lastUsed: now - 10_000 });
    browserManager.browsers.set('fresh.realm', { context: freshCtx, page: null, isHeadless: true, lastUsed: now });
    browserManager.browsers.set('empty.realm', { context: null, page: null, isHeadless: true, lastUsed: 0 });

    const origErr = console.error;
    const logs = [];
    console.error = (...a) => logs.push(a.join(' '));
    try {
      await browserManager.reapIdle(5_000);
    } finally {
      console.error = origErr;
    }

    assert.equal(oldCtx.closeCalls, 1);
    assert.equal(browserManager.browsers.has('old.realm'), false);
    assert.equal(freshCtx.closeCalls, 0);
    assert.equal(browserManager.browsers.has('fresh.realm'), true);
    assert.ok(logs.some((l) => l.includes('old.realm')));
  });

  test('startIdleReaper is disabled when idleMinutes <= 0', () => {
    const origIdle = browserManager.idleMinutes;
    const origTimer = browserManager.idleTimer;
    try {
      browserManager.idleMinutes = 0;
      browserManager.idleTimer = null;
      browserManager.startIdleReaper();
      assert.equal(browserManager.idleTimer, null);
    } finally {
      browserManager.idleMinutes = origIdle;
      browserManager.idleTimer = origTimer;
    }
  });
});
