/**
 * Microsoft Graph API Client for Outlook operations.
 */

import { httpRequest, type HttpResponse } from '../utils/http.js';
import { requireGraphTokenAsync } from '../utils/auth-guards.js';
import { ErrorCode, createError, type McpError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';

const GRAPH_BASE_URL = 'https://graph.microsoft.com/v1.0';

export async function graphRequest<T = unknown>(
  path: string,
  options: {
    method?: 'GET' | 'POST' | 'PATCH' | 'DELETE' | 'PUT';
    body?: unknown;
    headers?: Record<string, string>;
  } = {}
): Promise<Result<T, McpError>> {
  const tokenResult = await requireGraphTokenAsync();
  if (!tokenResult.ok) return tokenResult;

  const url = path.startsWith('http') ? path : `${GRAPH_BASE_URL}${path.startsWith('/') ? '' : '/'}${path}`;

  const headers: Record<string, string> = {
    Authorization: `Bearer ${tokenResult.value}`,
    Accept: 'application/json',
    ...(options.headers ?? {}),
  };

  let body: string | undefined;
  if (options.body !== undefined) {
    headers['Content-Type'] = 'application/json';
    body = JSON.stringify(options.body);
  }

  const res = await httpRequest<T>(url, {
    method: options.method ?? 'GET',
    headers,
    body,
  });

  if (!res.ok) return res;
  return ok(res.value.data);
}
