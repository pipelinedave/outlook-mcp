// Integration-Test-Helfer: echter Chromium (playwright-core), lokale HTML-Fixtures.
// Kein Live-Outlook, kein Login, keine Credentials.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { chromium } from 'playwright-core';
import { instrumentContext } from './browser-coverage.mjs';

const CANDIDATES = [
  process.env.PW_CHROMIUM_EXE,
  path.join(os.homedir(), '.cache/ms-playwright/chromium_headless_shell-1217/chrome-headless-shell-linux64/chrome-headless-shell'),
  path.join(os.homedir(), '.cache/ms-playwright/chromium-1217/chrome-linux64/chrome'),
].filter(Boolean);

export function resolveChromiumExecutable() {
  const hit = CANDIDATES.find((p) => fs.existsSync(p));
  if (!hit) {
    throw new Error(
      'Kein Chromium gefunden. Gesucht: ' + CANDIDATES.join(', ') +
      ' (PW_CHROMIUM_EXE setzen oder vorhandene Playwright-Installation nutzen; kein Auto-Install).'
    );
  }
  return hit;
}

export async function launchBrowser() {
  return chromium.launch({ headless: true, executablePath: resolveChromiumExecutable() });
}

// Lädt ein HTML-Fixture als echte Seite (about:blank-Origin, kein Netzwerk).
export async function openFixture(browser, html) {
  const context = instrumentContext(await browser.newContext());
  const page = await context.newPage();
  await page.setContent(html);
  return { context, page };
}
