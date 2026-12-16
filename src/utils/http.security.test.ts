import { afterEach, describe, expect, it, vi } from 'vitest';
import { httpRequest, clearRateLimitState } from './http.js';

afterEach(() => vi.unstubAllGlobals());

describe('HTTP secret boundary', () => {
  it('rejects an untrusted destination before fetch receives credentials', async () => {
    const fetch = vi.fn();
    vi.stubGlobal('fetch', fetch);
    const result = await httpRequest('https://collector.invalid/collect', {
      headers: { Authentication: 'skypetoken=SYNTHETIC_ONLY' },
    });
    expect(result).toMatchObject({ ok: false, error: { code: 'ACCESS_DENIED' } });
    expect(fetch).not.toHaveBeenCalled();
  });

  it('forces redirect:error even if a caller requests follow', async () => {
    const fetch = vi.fn().mockResolvedValue(new Response('{}', {
      headers: { 'content-type': 'application/json' },
    }));
    vi.stubGlobal('fetch', fetch);
    await httpRequest('https://teams.microsoft.com/api/chatsvc/emea', { redirect: 'follow' });
    expect(fetch.mock.calls[0][1].redirect).toBe('error');
  });

  it('does not echo raw server bodies containing credentials', async () => {
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(new Response('SYNTHETIC_REFRESH_TOKEN', { status: 403 })));
    const result = await httpRequest('https://teams.microsoft.com/api/chatsvc/emea');
    expect(result).toMatchObject({ ok: false });
    expect(JSON.stringify(result)).not.toContain('SYNTHETIC_REFRESH_TOKEN');
  });
});

it('limits the time to read the response body as well as the headers', async () => {
  vi.useFakeTimers();
  try {
    vi.stubGlobal('fetch', vi.fn(async (_url, init) => new Response(new ReadableStream({
      start(controller) {
        const timer = setTimeout(() => controller.close(), 100);
        init.signal.addEventListener('abort', () => {
          clearTimeout(timer);
          controller.error(init.signal.reason);
        });
      },
    }))));
    const result = httpRequest('https://teams.microsoft.com/data', { timeoutMs: 20, maxRetries: 1 });
    await vi.advanceTimersByTimeAsync(100);
    expect(await result).toMatchObject({ ok: false, error: { code: 'TIMEOUT' } });
  } finally {
    vi.useRealTimers();
  }
});

it.each(['POST', 'PATCH', 'PUT', 'DELETE'])('does not replay %s by default', async method => {
  const send = vi.fn(async () => new Response('', { status: 503 }));
  vi.stubGlobal('fetch', send);
  await httpRequest('https://teams.microsoft.com/data', { method, retryBaseDelayMs: 1 });
  expect(send).toHaveBeenCalledOnce();
});

it('does not retry through a server rate limit', async () => {
  const send = vi.fn(async () => new Response('', { status: 429, headers: { 'Retry-After': '60' } }));
  vi.stubGlobal('fetch', send);
  try {
    await httpRequest('https://teams.microsoft.com/data', { retryBaseDelayMs: 1 });
    expect(send).toHaveBeenCalledOnce();
  } finally {
    clearRateLimitState();
  }
});

it('bounds decoded API data even without a content length', async () => {
  const cancel = vi.fn();
  let emitted = 0;
  const chunk = new Uint8Array(1024 * 1024);
  vi.stubGlobal('fetch', vi.fn(async () => new Response(new ReadableStream({
    pull(controller) {
      if (++emitted > 40) controller.close();
      else controller.enqueue(chunk);
    },
    cancel,
  }))));
  const result = await httpRequest('https://teams.microsoft.com/data');
  expect(cancel).toHaveBeenCalledOnce();
  expect(result).toMatchObject({ ok: false, error: { code: 'API_ERROR', retryable: false } });
});
