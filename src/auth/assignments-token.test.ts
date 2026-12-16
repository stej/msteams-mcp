import { beforeEach, describe, expect, it, vi } from 'vitest';
import { getUserProfile, getUserDisplayName, extractAssignmentsToken, invalidateAccessToken, getValidSubstrateToken, extractMessageAuth, extractCsaToken, extractSubstrateToken } from './token-extractor.js';
import { readSessionState, writeSessionState, readTokenCache, type SessionState } from './session-store.js';
import { ASSIGNMENTS_APP_ID } from '../constants.js';

vi.mock('./session-store.js', async importOriginal => ({
  ...await importOriginal<typeof import('./session-store.js')>(),
  readSessionState: vi.fn(), writeSessionState: vi.fn(), readTokenCache: vi.fn(), writeTokenCache: vi.fn(),
}));

function token(aud: string, seconds = 3600) {
  return `eyJhbGciOiJub25lIn0.${Buffer.from(JSON.stringify({ aud, exp: Date.now() / 1000 + seconds })).toString('base64url')}.signature`;
}
function entry(secret: string, credentialType = 'AccessToken') {
  return { name: secret, value: JSON.stringify({ credentialType, target: 'EduAssignments.ReadWrite', secret }) };
}
function state(entries: ReturnType<typeof entry>[]): SessionState {
  return { cookies: [], origins: [{ origin: 'https://teams.microsoft.com', localStorage: entries }] };
}

beforeEach(() => vi.clearAllMocks());
describe('Assignments token selection', () => {
  it('rejects Graph tokens even when they have matching scopes and later expiry', () => {
    const expected = token(ASSIGNMENTS_APP_ID);
    const graph = token('00000003-0000-0000-c000-000000000000', 7200);
    expect(extractAssignmentsToken(state([entry(graph), entry(expected)]))?.token).toBe(expected);
    expect(extractAssignmentsToken(state([entry(graph)]))).toBeNull();
  });
  it('rejects non-access credentials and expired tokens', () => {
    expect(extractAssignmentsToken(state([entry(token(ASSIGNMENTS_APP_ID), 'IdToken'), entry(token(ASSIGNMENTS_APP_ID, -1))]))).toBeNull();
  });
  it('invalidates only the rejected token', () => {
    const rejected = token(ASSIGNMENTS_APP_ID);
    const unrelated = entry(token('graph'));
    vi.mocked(readSessionState).mockReturnValue(state([entry(rejected), unrelated]));
    invalidateAccessToken(rejected);
    expect(vi.mocked(writeSessionState).mock.calls[0][0].origins[0].localStorage).toEqual([unrelated]);
  });
});

it('never returns a Substrate token cached for a previous or missing session', () => {
  vi.mocked(readTokenCache).mockReturnValue({
    substrateToken: 'stale', substrateTokenExpiry: Date.now() + 3600000, extractedAt: Date.now(),
  });
  vi.mocked(readSessionState).mockReturnValue(null);
  expect(getValidSubstrateToken()).toBeNull();
  const current = token('substrate.office.com');
  vi.mocked(readSessionState).mockReturnValue(state([{
    name: 'active', value: JSON.stringify({ credentialType: 'AccessToken', target: 'SubstrateSearch', secret: current }),
  }]));
  expect(getValidSubstrateToken()).toBe(current);
});

it('refuses cached credentials when trusted origins disagree about the account', () => {
  const credential = (homeAccountId: string) => ({
    name: 'chatsvcagg.teams.microsoft.com', value: JSON.stringify({
      homeAccountId, secret: token(ASSIGNMENTS_APP_ID), credentialType: 'AccessToken',
    }),
  });
  const session = state([credential('first')]);
  session.origins.push({ origin: 'https://teams.cloud.microsoft', localStorage: [credential('second')] });
  session.cookies.push(
    { name: 'skypetoken_asm', domain: '.asm.skype.com', value: 'eyJ.' + Buffer.from('{"skypeid":"orgid:first"}').toString('base64url') + '.sig' },
    { name: 'authtoken', domain: 'teams.microsoft.com', value: 'other' },
  );
  expect(extractMessageAuth(session)).toBeNull();
  expect(extractCsaToken(session)).toBeNull();
  expect(extractAssignmentsToken(session)).toBeNull();
});

it('does not send credentials of a different type as API access tokens', () => {
  const credential = { name: 'chatsvcagg.teams.microsoft.com', value: JSON.stringify({
    secret: token('test'), credentialType: 'RefreshToken', target: 'SubstrateSearch',
  }) };
  const mixed = state([credential]);
  expect(extractCsaToken(mixed)).toBeNull();
  expect(extractSubstrateToken(mixed)).toBeNull();
});

it('refuses mismatched, expired and malformed messaging cookies', () => {
  const jwt = (claims: object) => 'eyJ.' + Buffer.from(JSON.stringify({
    exp: Date.now() / 1000 + 3600, ...claims,
  })).toString('base64url') + '.sig';
  const session = state([]);
  const auth = { name: 'authtoken', domain: 'teams.microsoft.com', value: jwt({ oid: 'first' }) };
  session.cookies.push({ name: 'skypetoken_asm', domain: '.asm.skype.com', value: jwt({ skypeid: 'orgid:first' }) }, auth);
  expect(extractMessageAuth(session)?.userMri).toBe('8:orgid:first');
  for (const value of [jwt({ oid: 'other' }), jwt({ oid: 'first', exp: 1 }), '%malformed']) {
    auth.value = value;
    expect(extractMessageAuth(session)).toBeNull();
  }
});

function identitySession(oid: string, tid: string): SessionState {
  const jwt = (claims: object) => 'eyJ.' + Buffer.from(JSON.stringify({
    exp: Date.now() / 1000 + 3600, ...claims,
  })).toString('base64url') + '.sig';
  const session = state([
    { name: 'unrelated', value: JSON.stringify({ displayName: 'Unrelated' }) },
    { name: 'chatsvcagg.teams.microsoft.com', value: JSON.stringify({
      credentialType: 'AccessToken', homeAccountId: 'home-id.home-tenant', realm: 'tenant',
      secret: jwt({ oid: 'guest-id', tid: 'tenant', name: 'Guest' }), target: 'SubstrateSearch',
    }) },
  ]);
  session.cookies.push(
    { name: 'skypetoken_asm', domain: '.asm.skype.com', value: jwt({ skypeid: '8:orgid:' + oid }) },
    { name: 'authtoken', domain: 'teams.microsoft.com', value: 'Bearer%3D' + jwt({ oid, tid }) },
  );
  return session;
}

it.each([['other', 'tenant'], ['guest-id', 'other']])(
  'rejects internally consistent cookies from a different MSAL account or tenant (%s, %s)', (oid, tid) => {
    const session = identitySession(oid, tid);
    expect(extractMessageAuth(session)).toBeNull();
    expect(extractSubstrateToken(session)).toBeNull();
    expect(extractCsaToken(session)).toBeNull();
    expect(getUserProfile(session)).toBeNull();
  },
);

it('compares guest identities in the resource tenant and uses the signed-in display name', () => {
  const session = identitySession('guest-id', 'TENANT');
  expect(extractMessageAuth(session)?.userMri).toBe('8:orgid:guest-id');
  expect(extractSubstrateToken(session)).not.toBeNull();
  expect(getUserDisplayName(session)).toBe('Guest');
});

it.each(['expired', 'wrong-type'])('finds the live token after a stale origin (%s)', kind => {
  const session = identitySession('guest-id', 'tenant');
  session.origins.unshift({ origin: 'https://teams.cloud.microsoft', localStorage: [{
    name: 'stale', value: JSON.stringify({
      target: 'SubstrateSearch', credentialType: kind === 'expired' ? 'AccessToken' : 'IdToken',
      secret: token('substrate.office.com', kind === 'expired' ? -100 : 60),
    }),
  }] });
  expect(extractSubstrateToken(session)).not.toBeNull();
  expect(getUserProfile(session)?.id).toBe('guest-id');
});

it.each([
  ['authtoken', 'teams.cloud.microsoft', { oid: 'guest-id' }],
  ['skypetoken_asm', '.emea.asyncgw.teams.microsoft.com', { skypeid: 'orgid:guest-id' }],
] as const)('uses the refreshed %s after an expired session cookie', (name, domain, claims) => {
  const session = identitySession('guest-id', 'tenant');
  const expected = extractMessageAuth(session);
  expect(expected).not.toBeNull();
  const expired = 'eyJ.' + Buffer.from(JSON.stringify({ exp: 1, ...claims })).toString('base64url') + '.sig';
  session.cookies.unshift({ name, domain, expires: -1, value: expired });
  expect(extractMessageAuth(session)).toEqual(expected);
});
