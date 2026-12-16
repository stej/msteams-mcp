import { describe, expect, it, vi } from 'vitest';

const fixtures = vi.hoisted(() => ({
  page: {},
  state: { cookies: [], origins: [] },
  launch: vi.fn(),
  closeBrowser: vi.fn(),
  closeContext: vi.fn(),
  newContext: vi.fn(),
  persistent: vi.fn(),
}));
vi.mock('playwright', () => ({
  chromium: {
    launch: fixtures.launch.mockImplementation(async () => ({
      newContext: fixtures.newContext,
      close: fixtures.closeBrowser,
    })),
    launchPersistentContext: fixtures.persistent,
  },
}));
vi.mock('../auth/session-store.js', async importOriginal => ({
  ...await importOriginal<typeof import('../auth/session-store.js')>(),
  ensureConfigDir: vi.fn(),
  readSessionState: () => fixtures.state,
  writeSessionState: vi.fn(),
}));
vi.mock('../utils/auth-guards.js', () => ({ clearRegionCache: vi.fn() }));

import { writeSessionState } from '../auth/session-store.js';
import { createBrowserContext, closeBrowser, saveSessionState } from './context.js';

describe('nonpersistent login storage', () => {
  it('restores an in-memory session without opening a persistent profile', async () => {
    fixtures.newContext.mockResolvedValue({
      newPage: async () => fixtures.page,
      close: fixtures.closeContext,
      browser: () => ({ close: fixtures.closeBrowser }),
    });
    const manager = await createBrowserContext();
    expect(fixtures.newContext).toHaveBeenCalledWith(expect.objectContaining({
      storageState: fixtures.state, acceptDownloads: false,
    }));
    expect(fixtures.launch).toHaveBeenCalledWith(expect.objectContaining({ chromiumSandbox: true }));
    expect(fixtures.persistent).not.toHaveBeenCalled();
    await closeBrowser(manager, false);
    expect(fixtures.closeContext).toHaveBeenCalled();
    expect(fixtures.closeBrowser).toHaveBeenCalled();
  });
});

it('leaves the previous session intact when the browser snapshot lacks a live Teams token', async () => {
  const context = { storageState: async () => ({ cookies: [], origins: [] }) };
  await expect(saveSessionState(context as never)).rejects.toThrow();
  expect(writeSessionState).not.toHaveBeenCalled();
});

it('saves a live Teams session against the snapshot restored in this context', async () => {
  const expiry = Math.floor(Date.now() / 1000) + 3600;
  const secret = 'eyJ0.' + Buffer.from(JSON.stringify({ exp: expiry })).toString('base64url') + '.test';
  const value = JSON.stringify({ credentialType: 'AccessToken', target: 'SubstrateSearch', secret });
  const session = { cookies: [], origins: [
    { origin: 'https://teams.microsoft.com', localStorage: [{ name: 'token', value }] },
  ] };
  fixtures.newContext.mockResolvedValue({
    newPage: async () => fixtures.page,
    storageState: async () => session,
    close: fixtures.closeContext,
    browser: () => ({ close: fixtures.closeBrowser }),
  });
  const manager = await createBrowserContext();
  await closeBrowser(manager);
  expect(writeSessionState).toHaveBeenCalledWith(session, fixtures.state);
});
