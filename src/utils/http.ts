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

export interface HttpOptions extends Omit<RequestInit, 'signal'> {
  timeoutMs?: number;
  maxRetries?: number;
  retryBaseDelayMs?: number;
  retryMaxDelayMs?: number;
}

export interface HttpResponse<T = unknown> {
  status: number;
  headers: Headers;
  data: T;
}

let rateLimitedUntil: number | null = null;

export async function httpRequest<T = unknown>(
  url: string,
  options: HttpOptions = {}
): Promise<Result<HttpResponse<T>>> {
  const {
    timeoutMs = 30000,
    maxRetries = 3,
    retryBaseDelayMs = 1000,
    retryMaxDelayMs = 10000,
    ...fetchOptions
  } = options;

  if (rateLimitedUntil && Date.now() < rateLimitedUntil) {
    const waitMs = rateLimitedUntil - Date.now();
    return err(createError(
      ErrorCode.RATE_LIMITED,
      `Rate limited. Retry after ${Math.ceil(waitMs / 1000)}s`,
      { retryable: true, retryAfterMs: waitMs }
    ));
  }

  let lastError: McpError | null = null;

  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      const result = await fetchWithTimeout<T>(url, fetchOptions, timeoutMs);
      if (result.ok) return result;

      lastError = result.error;

      if (result.error.code === ErrorCode.RATE_LIMITED && result.error.retryAfterMs) {
        rateLimitedUntil = Date.now() + result.error.retryAfterMs;
      }

      if (!result.error.retryable || attempt === maxRetries) {
        return result;
      }

      const baseDelay = Math.min(retryBaseDelayMs * Math.pow(2, attempt - 1), retryMaxDelayMs);
      const delay = baseDelay * (0.5 + Math.random() * 0.5);
      await new Promise(resolve => setTimeout(resolve, delay));
    } catch (error) {
      lastError = createError(
        ErrorCode.UNKNOWN,
        error instanceof Error ? error.message : String(error),
        { retryable: false }
      );
      if (attempt === maxRetries) return err(lastError);
    }
  }

  return err(lastError ?? createError(ErrorCode.UNKNOWN, 'Request failed'));
}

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
      signal: controller.signal,
    });
    clearTimeout(timeoutId);

    if (!response.ok) {
      const retryAfterMs = extractRetryAfter(response.headers);
      const errorText = await response.text().catch(() => '');
      return err(createError(
        classifyHttpError(response.status, errorText),
        `HTTP ${response.status}: ${errorText || response.statusText}`,
        { retryAfterMs }
      ));
    }

    const contentType = response.headers.get('content-type') || '';
    let data: T;
    if (contentType.includes('application/json')) {
      const text = await response.text();
      if (text) {
        try {
          data = JSON.parse(text) as T;
        } catch (parseError) {
          const msg = parseError instanceof Error ? parseError.message : String(parseError);
          return err(createError(
            ErrorCode.API_SCHEMA_CHANGED,
            `Invalid JSON in API response: ${msg}`,
            { retryable: false }
          ));
        }
      } else {
        data = {} as T;
      }
    } else {
      data = await response.text() as unknown as T;
    }

    return ok({
      status: response.status,
      headers: response.headers,
      data,
    });
  } catch (error) {
    clearTimeout(timeoutId);
    if (error instanceof Error) {
      if (error.name === 'AbortError') {
        return err(createError(ErrorCode.TIMEOUT, `Request timed out after ${timeoutMs}ms`, { retryable: true }));
      }
      if (error.message.includes('ECONNRESET') || error.message.includes('ETIMEDOUT') || error.message.includes('ENOTFOUND')) {
        return err(createError(ErrorCode.NETWORK_ERROR, error.message, { retryable: true }));
      }
    }
    return err(createError(ErrorCode.UNKNOWN, error instanceof Error ? error.message : String(error), { retryable: false }));
  }
}
