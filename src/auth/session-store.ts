/**
 * Secure session state storage.
 * 
 * Handles reading and writing session state with:
 * - Encryption at rest
 * - Restricted file permissions
 * - Refuses legacy credential formats
 * 
 * Session files are stored in a user-specific config directory (~/.msteams-mcp-secure/)
 * to ensure consistency regardless of how the server is invoked (npx, global install, etc.).
 */

import * as fs from 'fs';
import { createHash } from 'node:crypto';
import * as os from 'os';
import * as path from 'path';
import { encrypt, decrypt } from './crypto.js';
import { SESSION_EXPIRY_HOURS, TEAMS_HOSTS } from '../constants.js';
import * as log from '../utils/logger.js';
import { isTeamsCookieDomain, isTeamsUrl } from '../security/network-policy.js';
import { assertLocalPath, secureDirectory, windowsProtection } from '../security/windows-protection.js';

/**
 * User-specific config directory for teams-mcp-server.
 * - Windows: %USERPROFILE%\AppData\Local\msteams-mcp\
 * - macOS/Linux: ~/.msteams-mcp-secure/
 */
export const CONFIG_DIR = process.platform === 'win32'
  ? path.join(os.homedir(), 'AppData', 'Local', 'msteams-mcp')
  : path.join(os.homedir(), '.msteams-mcp-secure');
export const SESSION_STATE_PATH = path.join(CONFIG_DIR, 'session-state.json');
export const TOKEN_CACHE_PATH = path.join(CONFIG_DIR, 'token-cache.json');

// Keep the snapshot fingerprint out of the browser state and serialized data.
const versions = new WeakMap<object, string>();

/**
 * Ensures the config directory exists with secure permissions.
 */
let directorySecured = false;
export function ensureConfigDir(): void {
  if (!directorySecured) {
    secureDirectory(CONFIG_DIR);
    directorySecured = true;
  }
}

/** Session state as stored by Playwright. */
export interface SessionState {
  cookies: Array<{
    name: string;
    value: string;
    domain?: string;
    path?: string;
    expires?: number;
    httpOnly?: boolean;
    secure?: boolean;
    sameSite?: 'Strict' | 'Lax' | 'None';
  }>;
  origins: Array<{
    origin: string;
    localStorage: Array<{ name: string; value: string }>;
  }>;
}

/** Token cache structure. */
export interface TokenCache {
  substrateToken: string;
  substrateTokenExpiry: number;
  extractedAt: number;
}

/** Never follow an unchecked file or parent link, even for an existence check. */
function existsLocalFile(filePath: string): boolean {
  assertLocalPath(filePath);
  return fs.existsSync(filePath);
}

/** Compare and replace only the snapshot we actually loaded. */
function writeSecure(filePath: string, data: object, previous?: object | null): void {
  assertLocalPath(filePath);
  ensureConfigDir();
  const expected = previous ? versions.get(previous) ?? null : null;
  const encrypted = JSON.stringify(encrypt(JSON.stringify(data)));
  windowsProtection('CommitCredential', Buffer.from(JSON.stringify({ path: filePath, encrypted, expected })));
}

/**
 * Reads and decrypts data. Returns null if missing or undecryptable
 * (different machine, corrupted).
 */
function readSecure<T extends object>(filePath: string): T | null {
  try {
    if (!existsLocalFile(filePath)) return null;
    ensureConfigDir();
    const stats = fs.lstatSync(filePath);
    if (stats.isSymbolicLink() || stats.nlink > 1) throw new Error('Linked credential files are not allowed.');
    const encrypted = fs.readFileSync(filePath, 'utf8');
    const data = JSON.parse(decrypt(JSON.parse(encrypted))) as T;
    versions.set(data, createHash('sha256').update(encrypted).digest('hex'));
    return data;
  } catch {
    log.error('session-store', 'Credential cache could not be read or decrypted.');
    return null;
  }
}

/**
 * Checks if session state file exists.
 */
export function hasSessionState(): boolean {
  return existsLocalFile(SESSION_STATE_PATH);
}

/**
 * Reads the session state.
 */
export function readSessionState(): SessionState | null {
  return readSecure<SessionState>(SESSION_STATE_PATH);
}

/**
 * Writes the session state securely.
 */
export function writeSessionState(state: SessionState, previous: SessionState | null = state): void {
  writeSecure(SESSION_STATE_PATH, state, previous);
}

/**
 * Deletes the session state file.
 */
export function clearSessionState(): void {
  if (existsLocalFile(SESSION_STATE_PATH)) {
    windowsProtection('CommitCredential', Buffer.from(JSON.stringify({ path: SESSION_STATE_PATH, encrypted: null })));
  }
}

/**
 * Deletes protected credentials while preserving downloaded user files.
 */
export function clearAllLocalData(): void {
  clearSessionState();
  clearTokenCache();
  directorySecured = false;
}

/**
 * Gets the age of the session state in hours.
 */
export function getSessionAge(): number | null {
  if (!hasSessionState()) {
    return null;
  }

  const stats = fs.statSync(SESSION_STATE_PATH);
  const ageMs = Date.now() - stats.mtimeMs;
  return ageMs / (1000 * 60 * 60);
}

/**
 * Checks if session is likely expired (>12 hours old).
 */
export function isSessionLikelyExpired(): boolean {
  const age = getSessionAge();
  if (age === null) return true;
  return age > SESSION_EXPIRY_HOURS;
}

/**
 * Reads the token cache.
 */
export function readTokenCache(): TokenCache | null {
  return readSecure<TokenCache>(TOKEN_CACHE_PATH);
}

/**
 * Writes the token cache securely.
 */
export function writeTokenCache(cache: TokenCache): void {
  writeSecure(TOKEN_CACHE_PATH, cache);
}

/**
 * Clears the token cache.
 */
export function clearTokenCache(): void {
  if (existsLocalFile(TOKEN_CACHE_PATH)) {
    fs.unlinkSync(TOKEN_CACHE_PATH);
  }
}

/**
 * Known Teams origins (commercial and government clouds).
 * Used to find the correct origin in session state.
 */
const TEAMS_ORIGINS = TEAMS_HOSTS.map(host => `https://${host}`);

/**
 * Decodes a JWT token's payload without verifying the signature.
 */
export function decodeJwtPayload(token: string): Record<string, unknown> | null {
  try {
    const parts = token.split('.');
    if (parts.length < 2) return null;
    return JSON.parse(Buffer.from(parts[1], 'base64url').toString());
  } catch {
    return null;
  }
}

/** Prefer a live search credential during a Teams domain migration. */
function substrateStatus(origin: SessionState['origins'][number]): 'live' | 'stale' | null {
  let stale = false;
  for (const item of origin.localStorage ?? []) {
    try {
      const entry = JSON.parse(item.value);
      if (entry.credentialType !== 'AccessToken' || !entry.target?.includes('SubstrateSearch')
        || !entry.secret?.startsWith('ey')) continue;
      const exp = decodeJwtPayload(entry.secret)?.exp;
      if (typeof exp === 'number' && new Date(exp * 1000).getTime() > Date.now()) return 'live';
      stale = true;
    } catch {
      // Ignore non-credential storage entries.
    }
  }
  return stale ? 'stale' : null;
}

/** Compare local tenant identities separately from guest users' home accounts.
 * Decoded claims can veto a conflicting selection, never grant access.
 */
export function hasMixedIdentity(state: SessionState): boolean {
  const accounts = new Set<string>();
  const tenants = new Set<string>();
  const users = new Set<string>();
  function collect(values: Set<string>, value: unknown) {
    if (typeof value === 'string' && value) values.add(value.toLowerCase());
  }
  function collectClaims(token: string) {
    const claims = decodeJwtPayload(token);
    collect(users, claims?.oid);
    collect(tenants, claims?.tid);
    if (typeof claims?.skypeid === 'string') {
      collect(users, /^(?:8:)?orgid:(.+)$/i.exec(claims.skypeid)?.[1]);
    }
  }
  for (const origin of state.origins ?? []) {
    if (!isTeamsUrl(origin.origin)) continue;
    for (const item of origin.localStorage ?? []) {
      try {
        const entry = JSON.parse(item.value);
        if (!['AccessToken', 'RefreshToken', 'IdToken'].includes(entry?.credentialType)) continue;
        collect(accounts, entry.homeAccountId);
        collect(tenants, entry.realm);
        if (entry.credentialType !== 'RefreshToken') collectClaims(entry.secret);
      } catch {
        // Not an MSAL credential.
      }
    }
  }
  for (const cookie of state.cookies ?? []) {
    if (!isTeamsCookieDomain(cookie.domain) || !['authtoken', 'skypetoken_asm'].includes(cookie.name)) continue;
    if (cookie.expires !== undefined && cookie.expires !== -1 && cookie.expires * 1000 <= Date.now()) continue;
    try {
      collectClaims(cookie.name === 'authtoken' ? decodeURIComponent(cookie.value).replace(/^Bearer=/, '') : cookie.value);
    } catch {
      // Malformed cookies are rejected when extracting messaging credentials.
    }
  }
  return accounts.size > 1 || tenants.size > 1 || users.size > 1;
}

/**
 * Gets the Teams origin from session state.
 * Checks multiple known Teams domains to support government clouds.
 *
 * Prefers an origin that has a SubstrateSearch token so Outlook/email and
 * Substrate search keep working when both teams.cloud.microsoft and
 * teams.microsoft.com are present in the saved session (common after the
 * New Teams host migration).
 */
export function getTeamsOrigin(state: SessionState): SessionState['origins'][number] | null {
  if (!state.origins || hasMixedIdentity(state)) return null;

  const trustedOrigins = state.origins.filter(o => isTeamsUrl(o.origin));
  let stale: SessionState['origins'][number] | undefined;
  for (const origin of trustedOrigins) {
    const status = substrateStatus(origin);
    if (status === 'live') return origin;
    if (status === 'stale') stale ??= origin;
  }
  // HTTP renewal still needs the old MSAL cache when all tokens have expired.
  if (stale) return stale;

  // Try known Teams origins in priority order
  for (const knownOrigin of TEAMS_ORIGINS) {
    const origin = trustedOrigins.find(o => o.origin === knownOrigin);
    if (origin) return origin;
  }

  // Fallback: any origin on a known Teams host
  return null;
}
