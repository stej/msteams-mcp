import { AsyncLocalStorage } from 'node:async_hooks';
import { ErrorCode, createError } from '../types/errors.js';

/** The SDK cancels individual calls even when the session and token refresh are shared. */
export const requestSignal = new AsyncLocalStorage<AbortSignal>();

export function withRequestCancellation(timeout: AbortSignal): AbortSignal {
  const request = requestSignal.getStore();
  return request ? AbortSignal.any([request, timeout]) : timeout;
}

export function cancellationError() {
  return createError(ErrorCode.API_ERROR, 'Teams request cancelled.', { retryable: false });
}
