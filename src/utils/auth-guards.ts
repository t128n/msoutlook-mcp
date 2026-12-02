/**
 * Auth guards for API operations.
 */

import { getValidGraphToken, getValidSubstrateToken, extractGraphToken, extractSubstrateToken } from '../auth/token-extractor.js';
import { refreshCoreTokens } from '../auth/token-refresh.js';
import { TOKEN_REFRESH_THRESHOLD_MS } from '../constants.js';
import { ErrorCode, createError, type McpError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';

export async function requireGraphTokenAsync(): Promise<Result<string, McpError>> {
  const extracted = extractGraphToken();
  if (!extracted || extracted.expiry.getTime() - Date.now() < TOKEN_REFRESH_THRESHOLD_MS) {
    const refreshRes = await refreshCoreTokens();
    if (!refreshRes.ok) return refreshRes;
  }

  const token = getValidGraphToken();
  if (!token) {
    return err(createError(ErrorCode.AUTH_REQUIRED, 'No valid Microsoft Graph token available. Call outlook_login.'));
  }
  return ok(token);
}

export async function requireSubstrateTokenAsync(): Promise<Result<string, McpError>> {
  const extracted = extractSubstrateToken();
  if (!extracted || extracted.expiry.getTime() - Date.now() < TOKEN_REFRESH_THRESHOLD_MS) {
    const refreshRes = await refreshCoreTokens();
    if (!refreshRes.ok) return refreshRes;
  }

  const token = getValidSubstrateToken();
  if (!token) {
    return err(createError(ErrorCode.AUTH_REQUIRED, 'No valid Substrate search token available. Call outlook_login.'));
  }
  return ok(token);
}
