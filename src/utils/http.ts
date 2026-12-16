/**
 * HTTP utilities with retry, timeout, and error handling.
 */

import { 
  ErrorCode, 
  createError, 
  classifyHttpError, 
  extractRetryAfter,
  type McpError,
} from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';
import { isAllowedApiUrl } from '../security/network-policy.js';
import { setTimeout as sleep } from 'node:timers/promises';
import { requestSignal, withRequestCancellation, cancellationError } from './request-signal.js';

/** Options for HTTP requests. */
export interface HttpOptions extends Omit<RequestInit, 'signal'> {
  /** Timeout in milliseconds (default: 30000). */
  timeoutMs?: number;
  /** Maximum attempts (default: 3 for reads, 1 otherwise). */
  maxRetries?: number;
  /** Base delay for exponential backoff in ms (default: 1000). */
  retryBaseDelayMs?: number;
  /** Maximum delay between retries in ms (default: 10000). */
  retryMaxDelayMs?: number;
}

/** Successful HTTP response. */
export interface HttpResponse<T = unknown> {
  status: number;
  headers: Headers;
  data: T;
}

/** Rate limit state tracking. */
let rateLimitedUntil: number | null = null;

/**
 * Makes an HTTP request with timeout, retry, and error handling.
 */
export async function httpRequest<T = unknown>(
  url: string,
  options: HttpOptions = {}
): Promise<Result<HttpResponse<T>>> {
  const {
    timeoutMs = 30000,
    maxRetries = ['GET', 'HEAD'].includes(options.method?.toUpperCase() ?? 'GET') ? 3 : 1,
    retryBaseDelayMs = 1000,
    retryMaxDelayMs = 10000,
    ...fetchOptions
  } = options;

  if (!isAllowedApiUrl(url)) {
    return err(createError(ErrorCode.ACCESS_DENIED, 'The API destination is not allowed.', { retryable: false }));
  }

  // Check rate limit state
  if (rateLimitedUntil && Date.now() < rateLimitedUntil) {
    const waitMs = rateLimitedUntil - Date.now();
    return err(createError(
      ErrorCode.RATE_LIMITED,
      `Rate limited. Retry after ${Math.ceil(waitMs / 1000)}s`,
      { retryable: true, retryAfterMs: waitMs }
    ));
  }

  const signal = requestSignal.getStore();
  let lastError: McpError | null = null;

  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    if (signal?.aborted) return err(cancellationError());
    try {
      const result = await fetchWithTimeout<T>(url, fetchOptions, timeoutMs);
      if (signal?.aborted) return err(cancellationError());
      
      if (result.ok) {
        return result;
      }

      lastError = result.error;

      // Handle rate limiting
      if (result.error.code === ErrorCode.RATE_LIMITED && result.error.retryAfterMs) {
        rateLimitedUntil = Date.now() + result.error.retryAfterMs;
        return result;
      }

      // Don't retry non-retryable errors
      if (!result.error.retryable) {
        return result;
      }

      // Don't retry on last attempt
      if (attempt === maxRetries) {
        return result;
      }

      // Calculate backoff delay with jitter to avoid thundering herd
      const baseDelay = Math.min(
        retryBaseDelayMs * Math.pow(2, attempt - 1),
        retryMaxDelayMs
      );
      const delay = baseDelay * (0.5 + Math.random() * 0.5);
      
      await sleep(delay, undefined, { signal });
      
    } catch {
      if (signal?.aborted) return err(cancellationError());
      // Unexpected errors
      lastError = createError(
        ErrorCode.UNKNOWN,
        'HTTP request failed.',
        { retryable: false }
      );
      
      if (attempt === maxRetries) {
        return err(lastError);
      }
    }
  }

  return err(lastError ?? createError(ErrorCode.UNKNOWN, 'Request failed'));
}

/** Bound decompressed API responses. File downloads use their own streaming path. */
export async function readApiText(response: Response): Promise<string> {
  const reader = response.body?.getReader();
  if (!reader) return '';
  const decoder = new TextDecoder();
  let bytes = 0;
  let text = '';
  try {
    for (;;) {
      const { value, done } = await reader.read();
      if (done) return text + decoder.decode();
      bytes += value.byteLength;
      if (bytes > 32 * 1024 * 1024) {
        await reader.cancel().catch(() => {});
        throw new ResponseTooLarge();
      }
      text += decoder.decode(value, { stream: true });
    }
  } finally {
    reader.releaseLock();
  }
}

class ResponseTooLarge extends Error {}

/**
 * Makes a single fetch request with timeout.
 */
async function fetchWithTimeout<T>(
  url: string,
  options: RequestInit,
  timeoutMs: number
): Promise<Result<HttpResponse<T>>> {
  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), timeoutMs);

  try {
    const response = await fetch(url, {
      ...options,
      redirect: 'error',
      signal: withRequestCancellation(controller.signal),
    });

    // Handle error responses
    if (!response.ok) {
      const retryAfterMs = extractRetryAfter(response.headers);
      await response.body?.cancel().catch(() => {});
      
      return err(createError(
        classifyHttpError(response.status),
        `HTTP ${response.status}`,
        { retryAfterMs }
      ));
    }

    // Parse JSON response
    const contentType = response.headers.get('content-type') || '';
    let data: T;
    
    if (contentType.includes('application/json')) {
      const text = await readApiText(response);
      data = text ? JSON.parse(text) as T : {} as T;
    } else {
      data = await readApiText(response) as unknown as T;
    }

    return ok({
      status: response.status,
      headers: response.headers,
      data,
    });

  } catch (error) {
    if (error instanceof ResponseTooLarge) {
      return err(createError(ErrorCode.API_ERROR, 'API response exceeds 32 MiB.', {
        retryable: false, suggestions: ['Request fewer items or a smaller time range'],
      }));
    }
    if (error instanceof Error) {
      if (error.name === 'AbortError') {
        return err(createError(
          ErrorCode.TIMEOUT,
          `Request timed out after ${timeoutMs}ms`,
          { retryable: true }
        ));
      }

      if (error.message.includes('ECONNRESET') || 
          error.message.includes('ETIMEDOUT') ||
          error.message.includes('ENOTFOUND')) {
        return err(createError(
          ErrorCode.NETWORK_ERROR,
          'Network request failed.',
          { retryable: true }
        ));
      }
    }

    return err(createError(
      ErrorCode.UNKNOWN,
      'HTTP request failed.',
      { retryable: false }
    ));
  } finally {
    clearTimeout(timeoutId);
  }
}

/**
 * Clears the rate limit state (for testing).
 */
export function clearRateLimitState(): void {
  rateLimitedUntil = null;
}
