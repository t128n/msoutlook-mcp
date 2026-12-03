/**
 * Auth guards for API operations.
 */

import {
  getValidGraphToken,
  getValidSubstrateToken,
  getValidOutlookServiceToken,
  extractGraphToken,
  extractSubstrateToken,
  extractOutlookServiceToken,
  hasGraphMailScopes,
} from '../auth/token-extractor.js';
import { refreshCoreTokens } from '../auth/token-refresh.js';
import { TOKEN_REFRESH_THRESHOLD_MS } from '../constants.js';
import { ErrorCode, createError, type McpError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';

export interface ApiTokenInfo {
  token: string;
  baseUrl: string;
}

function isFresh(expiry: Date): boolean {
  return expiry.getTime() - Date.now() >= TOKEN_REFRESH_THRESHOLD_MS;
}

export async function requireApiTokenAsync(): Promise<Result<ApiTokenInfo, McpError>> {
  const outlook = extractOutlookServiceToken();
  if (outlook && isFresh(outlook.expiry)) {
    return ok({
      token: outlook.token,
      baseUrl: 'https://outlook.office.com/api/v2.0',
    });
  }

  const graph = extractGraphToken();
  if (graph && isFresh(graph.expiry) && hasGraphMailScopes(graph.token)) {
    return ok({
      token: graph.token,
      baseUrl: 'https://graph.microsoft.com/v1.0',
    });
  }

  const refreshRes = await refreshCoreTokens();
  if (!refreshRes.ok) return refreshRes;

  const refreshedOutlook = extractOutlookServiceToken();
  if (refreshedOutlook) {
    return ok({
      token: refreshedOutlook.token,
      baseUrl: 'https://outlook.office.com/api/v2.0',
    });
  }

  const refreshedGraph = extractGraphToken();
  if (refreshedGraph) {
    return ok({
      token: refreshedGraph.token,
      baseUrl: 'https://graph.microsoft.com/v1.0',
    });
  }

  return err(createError(ErrorCode.AUTH_REQUIRED, 'No valid Outlook or Graph token available. Call outlook_login.'));
}

export async function requireGraphTokenAsync(): Promise<Result<string, McpError>> {
  const tokenInfo = await requireApiTokenAsync();
  if (!tokenInfo.ok) return tokenInfo;
  return ok(tokenInfo.value.token);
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
