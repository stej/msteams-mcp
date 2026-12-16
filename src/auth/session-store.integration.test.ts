import { afterAll, expect, it, vi } from 'vitest';
import { existsSync, linkSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';

const profile = mkdtempSync(join(tmpdir(), 'msteams-isolated-'));
vi.doMock('os', () => ({ homedir: () => profile }));
const store = await import('./session-store.js');
const session = store.SESSION_STATE_PATH;
if (session !== join(profile, 'AppData', 'Local', 'msteams-mcp', 'session-state.json')) {
  throw new Error('Tests require an isolated Windows profile');
}

afterAll(() => {
  if (dirname(resolve(profile)) !== resolve(tmpdir())) throw new Error('Unexpected temporary profile');
  rmSync(profile, { recursive: true, force: true });
});

const initial = { cookies: [{ name: 'test', value: 'SYNTHETIC_OLD' }], origins: [] };

it('publishes encrypted snapshots without overwriting a linked file', () => {
  const unrelated = join(profile, 'unrelated.txt');
  store.ensureConfigDir();
  writeFileSync(unrelated, 'keep');
  linkSync(unrelated, session);
  try {
    try { store.writeSessionState(initial); } catch { /* refusing the link is also safe */ }
    expect(readFileSync(unrelated, 'utf8')).toBe('keep');
  } finally {
    store.clearSessionState();
  }
}, 30000);

it('rejects a stale refresh after another writer saves or resets the account', () => {
  store.writeSessionState(initial);
  expect(readFileSync(session, 'utf8')).not.toContain('SYNTHETIC_OLD');
  const first = store.readSessionState()!;
  const second = store.readSessionState()!;
  expect(first).toEqual(initial);
  second.cookies[0].value = 'SYNTHETIC_NEW';
  store.writeSessionState(second);
  expect(() => store.writeSessionState(first)).toThrow();
  expect(store.readSessionState()).toEqual(second);
  const old = store.readSessionState()!;
  store.clearSessionState();
  expect(() => store.writeSessionState(old)).toThrow();
  expect(existsSync(session)).toBe(false);
  store.writeSessionState(initial);
  expect(store.readSessionState()).toEqual(initial);
}, 60000);
