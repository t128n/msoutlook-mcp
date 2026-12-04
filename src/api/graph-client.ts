/**
 * Unified API Client for Outlook operations (Exchange REST & Graph).
 */

import { httpRequest } from '../utils/http.js';
import { requireApiTokenAsync } from '../utils/auth-guards.js';
import { isExchangeRestBaseUrl, toExchangeRestPayload } from './exchange-rest.js';
import { ErrorCode, createError, type McpError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';

/**
 * Validates that a Graph/Exchange list response is an object with a `value` array.
 * Surfaces `API_SCHEMA_CHANGED` when upstream response shape drifts.
 */
export function expectGraphList<T = any>(data: unknown, context: string): Result<T[], McpError> {
  if (!data || typeof data !== 'object' || !Array.isArray((data as { value?: unknown }).value)) {
    return err(
      createError(
        ErrorCode.API_SCHEMA_CHANGED,
        `Unexpected response shape from ${context}: missing expected "value" array.`,
        { retryable: false }
      )
    );
  }
  return ok((data as { value: T[] }).value);
}

export async function graphRequest<T = unknown>(
  path: string,
  options: {
    method?: 'GET' | 'POST' | 'PATCH' | 'DELETE' | 'PUT';
    body?: unknown;
    headers?: Record<string, string>;
  } = {}
): Promise<Result<T, McpError>> {
  const tokenResult = await requireApiTokenAsync();
  if (!tokenResult.ok) return tokenResult;

  const { token, baseUrl } = tokenResult.value;
  const url = path.startsWith('http') ? path : `${baseUrl}${path.startsWith('/') ? '' : '/'}${path}`;

  const headers: Record<string, string> = {
    Authorization: `Bearer ${token}`,
    Accept: 'application/json',
    ...(options.headers ?? {}),
  };

  let body: string | undefined;
  if (options.body !== undefined) {
    headers['Content-Type'] = 'application/json';
    const payload = isExchangeRestBaseUrl(baseUrl)
      ? toExchangeRestPayload(options.body)
      : options.body;
    body = JSON.stringify(payload);
  }

  const res = await httpRequest<T>(url, {
    method: options.method ?? 'GET',
    headers,
    body,
  });

  if (!res.ok) return res;
  return ok(res.value.data);
}
