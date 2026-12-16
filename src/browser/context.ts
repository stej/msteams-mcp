/**
 * Nonpersistent browser contexts: raw cookies/MSAL storage are not kept in a
 * reusable browser profile. Only the DPAPI-protected session is persisted.
 */
import { chromium, type BrowserContext, type BrowserContextOptions, type Page } from 'playwright';
import { ensureConfigDir, readSessionState, writeSessionState } from '../auth/session-store.js';
import { extractSubstrateToken } from '../auth/token-extractor.js';
import { clearRegionCache } from '../utils/auth-guards.js';

const restoredSessions = new WeakMap<BrowserContext, ReturnType<typeof readSessionState>>();

export interface BrowserManager {
  context: BrowserContext;
  page: Page;
}

export async function createBrowserContext(
  { headless = true }: { headless?: boolean } = {}
): Promise<BrowserManager> {
  ensureConfigDir();
  const browser = await chromium.launch({
    headless,
    channel: 'chrome',
    chromiumSandbox: true,
  });
  try {
    const state = readSessionState();
    const context = await browser.newContext({
      viewport: { width: 1280, height: 800 },
      acceptDownloads: false,
      storageState: state ? state as BrowserContextOptions['storageState'] : undefined,
    });
    restoredSessions.set(context, state);
    const page = await context.newPage();
    return { context, page };
  } catch {
    await browser.close();
    throw new Error('Could not create the isolated Teams browser context.');
  }
}

export async function saveSessionState(context: BrowserContext): Promise<void> {
  const state = await context.storageState();
  if (!extractSubstrateToken(state)) throw new Error('A live Teams session is required.');
  writeSessionState(state, restoredSessions.get(context) ?? null);
  clearRegionCache();
}

export async function closeBrowser(manager: BrowserManager, saveSession = true): Promise<void> {
  const browser = manager.context.browser();
  try {
    if (saveSession) await saveSessionState(manager.context);
  } finally {
    try {
      await manager.context.close();
    } finally {
      await browser?.close();
    }
  }
}
