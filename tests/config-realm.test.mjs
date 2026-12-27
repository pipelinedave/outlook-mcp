import { test, describe, before, after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

// ===========================================================================
// Batch 7d: config.js — expandPlaywrightCache (Luecke 44-49) +
// getProfileDirForRealm (Luecke 63-68).
//
// config.js loest den Chrome-Pfad beim MODULE-LOAD auf (detectChromePath laeuft
// auf Top-Level-Ebene), deshalb wird der fs-Tastatur-Code SELEKTIV gepatcht,
// bevor die Datei fresh dynamisch importiert wird. Jede Testdatei laeuft in
// einem eigenen node--test-Prozess -> keine Kontamination anderer Tests.
// ===========================================================================

const FAKE_BASE = path.join(os.homedir(), '.cache/ms-playwright');
const FAKE_CHROME = path.join(FAKE_BASE, 'chromium-999', 'chrome-linux64', 'chrome');

const origExists = fs.existsSync;
const origReaddir = fs.readdirSync;

let config = null;
const savedEnv = {};
const ENV_KEYS = ['OUTLOOK_MCP_CHROME_PATH', 'OUTLOOK_MCP_PROFILE_DIR', 'OUTLOOK_MCP_REALM', 'OUTLOOK_MCP_HEADLESS'];

before(async () => {
  for (const key of ENV_KEYS) {
    savedEnv[key] = process.env[key];
    delete process.env[key];
  }
  // Selektiv: nur der Fake-Pfad wird vorgeschoben, alles andere bleibt echt.
  fs.existsSync = (p) => {
    const s = String(p);
    if (s === FAKE_BASE || s === FAKE_CHROME) return true;
    return origExists(p);
  };
  fs.readdirSync = (p) => (String(p) === FAKE_BASE ? ['chromium-999'] : origReaddir(p));
  config = (await import('../src/config.js')).config;
});

after(() => {
  fs.existsSync = origExists;
  fs.readdirSync = origReaddir;
  for (const [key, value] of Object.entries(savedEnv)) {
    if (value === undefined) delete process.env[key];
    else process.env[key] = value;
  }
});

describe('config.js (Batch 7d)', () => {
  test('expandPlaywrightCache: Chrome aus gepatchtem Playwright-Cache gefunden', () => {
    assert.equal(
      config.chromePath,
      FAKE_CHROME,
      'die Erkennung lief gegen den Fake-Cache (readdirSync + existsSync)'
    );
  });

  test('getProfileDirForRealm: Default-Realm -> Basisprofil, andere -> Suffix', () => {
    const base = path.join(os.homedir(), '.outlook-browser-profile');
    assert.equal(config.getProfileDirForRealm('d-velop.de'), base, 'Default-Realm behaelt das Basisprofil (Migration)');
    assert.equal(config.getProfileDirForRealm(null), base);
    assert.equal(config.getProfileDirForRealm(undefined), base);
    assert.equal(config.getProfileDirForRealm('adesso.de'), `${base}-adesso.de`);
    assert.equal(config.getProfileDirForRealm('bad realm!x'), `${base}-bad_realm_x`, 'unsichere Zeichen werden ersetzt');
  });
});
