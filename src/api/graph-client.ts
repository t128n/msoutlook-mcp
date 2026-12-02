/**
 * Unified API Client for Outlook operations (Exchange REST & Graph).
 */

import { httpRequest } from '../utils/http.js';
import { requireApiTokenAsync } from '../utils/auth-guards.js';
import { isExchangeRestBaseUrl, toExchangeRestPayload } from './exchange-rest.js';
import { type McpError } from '../types/errors.js';
import { type Result, ok } from '../types/result.js';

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
