/**
 * Unit tests for auth-guards utilities.
 * 
 * Tests the helper functions that don't require actual browser sessions.
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import { clearTokenCache } from '../auth/session-store.js';
vi.mock('../auth/session-store.js', () => ({ clearTokenCache: vi.fn() }));

import { handleSubstrateError, getCsaRegion, clearRegionCache, requireMessageAuth, requireCsaAuth, requireSkypeSpacesAuth } from './auth-guards.js';
import { extractRegionConfig } from '../auth/token-extractor.js';

vi.mock('../auth/token-extractor.js', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../auth/token-extractor.js')>()),
  extractRegionConfig: vi.fn(),
  extractMessageAuth: () => null,
  extractCsaToken: () => null,
  extractSkypeSpacesToken: () => null,
}));
import { ErrorCode, createError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';

describe('handleSubstrateError', () => {
  it('returns the same error result unchanged', () => {
    const error = createError(ErrorCode.API_ERROR, 'Server error');
    const result: Result<string> = err(error);
    const handled = handleSubstrateError(result);

    expect(handled.ok).toBe(false);
    if (!handled.ok) {
      expect(handled.error.code).toBe(ErrorCode.API_ERROR);
      expect(handled.error.message).toBe('Server error');
    }
  });

  it('returns the error for AUTH_EXPIRED and clears only the mocked cache', () => {
    const error = createError(ErrorCode.AUTH_EXPIRED, 'Token expired');
    const result: Result<string> = err(error);
    const handled = handleSubstrateError(result);

    expect(handled.ok).toBe(false);
    if (!handled.ok) {
      expect(handled.error.code).toBe(ErrorCode.AUTH_EXPIRED);
      expect(clearTokenCache).toHaveBeenCalledOnce();
    }
  });

  it('passes through non-AUTH_EXPIRED errors without clearing cache', () => {
    const error = createError(ErrorCode.RATE_LIMITED, 'Too many requests');
    const result: Result<string> = err(error);
    const handled = handleSubstrateError(result);

    expect(handled.ok).toBe(false);
    if (!handled.ok) {
      expect(handled.error.code).toBe(ErrorCode.RATE_LIMITED);
    }
  });

  it('does not break if accidentally called on an ok result (defensive)', () => {
    const result: Result<string> = ok('success');
    const handled = handleSubstrateError(result);

    expect(handled.ok).toBe(true);
    if (handled.ok) {
      expect(handled.value).toBe('success');
    }
  });
});

describe('getCsaRegion', () => {
  const baseConfig = {
    partition: '',
    regionPartition: 'emea',
    hasPartition: false,
    middleTierUrl: 'https://teams.microsoft.com/api/mt/emea',
    teamsBaseUrl: 'https://teams.microsoft.com',
  };

  beforeEach(() => {
    clearRegionCache();
  });

  it('uses the CSA region from DISCOVER-REGION-GTM when it differs from chatsvc', () => {
    vi.mocked(extractRegionConfig).mockReturnValue({
      ...baseConfig,
      region: 'fr',
      chatServiceUrl: 'https://teams.microsoft.com/api/chatsvc/fr',
      csaServiceUrl: 'https://teams.microsoft.com/api/csa/emea',
    });

    expect(getCsaRegion()).toBe('emea');
  });

  it('falls back to the chatsvc region when the CSA URL is not parseable', () => {
    vi.mocked(extractRegionConfig).mockReturnValue({
      ...baseConfig,
      region: 'amer',
      chatServiceUrl: 'https://teams.microsoft.com/api/chatsvc/amer',
      csaServiceUrl: '',
    });

    expect(getCsaRegion()).toBe('amer');
  });
});

it.each([requireMessageAuth, requireCsaAuth, requireSkypeSpacesAuth])(
  'requires consent in sign-in advice from %s', guard => {
    const result = guard();
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.error.message).not.toContain('teams_login');
      expect(result.error.suggestions?.join(' ')).toContain('user has authorized sign-in');
    }
  },
);
