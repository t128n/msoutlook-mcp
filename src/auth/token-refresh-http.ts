/**
 * Browserless token refresh via direct HTTP calls to Azure AD.
 */

import {
  readSessionState,
  writeSessionState,
  clearTokenCache,
  getOutlookOrigin,
  type SessionState,
} from './session-store.js';
import { decodeJwtPayload, GRAPH_AUDIENCES } from './token-extractor.js';
import { DEFAULT_CLIENT_ID, SCOPES } from '../constants.js';
import { ErrorCode, createError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';
import * as log from '../utils/logger.js';

interface MsalRefreshToken {
  credentialType: 'RefreshToken';
  homeAccountId: string;
  environment: string;
  clientId: string;
  secret: string;
  expiresOn?: string;
  lastUpdatedAt?: string;
}

interface MsalAccessToken {
  credentialType: 'AccessToken';
  homeAccountId: string;
  environment: string;
  clientId: string;
  realm: string;
  target: string;
  tokenType: string;
  secret: string;
  expiresOn: string;
  extendedExpiresOn: string;
  cachedAt: string;
}

interface MsalCacheInfo {
  refreshToken: string;
  clientId: string;
  tenantId: string;
  homeAccountId: string;
  environment: string;
  refreshTokenKey: string;
}

interface TokenResponse {
  access_token: string;
  refresh_token?: string;
  token_type: string;
  expires_in: number;
  scope: string;
  ext_expires_in?: number;
}

const TOKEN_ENDPOINT = 'https://login.microsoftonline.com/{tenantId}/oauth2/v2.0/token';
const REFRESH_TIMEOUT_MS = 15000;

export type RefreshResource = 'graph' | 'substrate' | 'outlook';

const RESOURCE_SCOPES: Record<RefreshResource, { scopes: string; label: string }> = {
  graph: {
    scopes: SCOPES.GRAPH,
    label: 'Microsoft Graph',
  },
  substrate: {
    scopes: SCOPES.SUBSTRATE,
    label: 'Substrate Search',
  },
  outlook: {
    scopes: SCOPES.OUTLOOK_SERVICE,
    label: 'Outlook Service',
  },
};

function extractMsalInfo(state: SessionState): { cacheInfo?: MsalCacheInfo; missing?: string } {
  let refreshToken: MsalRefreshToken | null = null;
  let refreshTokenKey: string | null = null;
  let tenantId: string | null = null;

  for (const origin of state.origins) {
    for (const item of origin.localStorage) {
      try {
        const entry = JSON.parse(item.value);
        if (entry.credentialType === 'RefreshToken' && entry.secret) {
          refreshToken = entry as MsalRefreshToken;
          refreshTokenKey = item.name;
        }
        if (entry.credentialType === 'AccessToken' && entry.realm && !tenantId) {
          tenantId = entry.realm;
        }
      } catch {
        continue;
      }
    }
  }

  if (!refreshToken || !refreshTokenKey || !tenantId) {
    return { missing: `refreshToken: ${!!refreshToken}, tenantId: ${!!tenantId}` };
  }

  return {
    cacheInfo: {
      refreshToken: refreshToken.secret,
      clientId: refreshToken.clientId || DEFAULT_CLIENT_ID,
      tenantId,
      homeAccountId: refreshToken.homeAccountId || '',
      environment: refreshToken.environment || 'login.windows.net',
      refreshTokenKey,
    },
  };
}

async function refreshAccessToken(
  tenantId: string,
  clientId: string,
  refreshToken: string,
  scopes: string,
  origin: string,
): Promise<Result<TokenResponse>> {
  const url = TOKEN_ENDPOINT.replace('{tenantId}', tenantId);
  const body = new URLSearchParams({
    grant_type: 'refresh_token',
    client_id: clientId,
    refresh_token: refreshToken,
    scope: scopes,
  });

  try {
    const response = await fetch(url, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/x-www-form-urlencoded',
        'Origin': origin,
      },
      body: body.toString(),
      signal: AbortSignal.timeout(REFRESH_TIMEOUT_MS),
    });

    if (!response.ok) {
      const errorText = await response.text().catch(() => '');
      let errorDetail = `HTTP ${response.status}`;
      try {
        const errorJson = JSON.parse(errorText);
        if (errorJson.error_description) errorDetail = errorJson.error_description;
      } catch {
        errorDetail = `HTTP ${response.status}: ${errorText.substring(0, 200)}`;
      }

      const isAuthError = response.status === 400 || response.status === 401;
      return err(createError(
        isAuthError ? ErrorCode.AUTH_EXPIRED : ErrorCode.UNKNOWN,
        `Token refresh failed: ${errorDetail}`,
        { retryable: !isAuthError }
      ));
    }

    const data = await response.json() as TokenResponse;
    return ok(data);
  } catch (error) {
    if (error instanceof Error && error.name === 'TimeoutError') {
      return err(createError(ErrorCode.TIMEOUT, 'Token refresh request timed out', { retryable: true }));
    }
    return err(createError(
      ErrorCode.NETWORK_ERROR,
      `Token refresh network error: ${error instanceof Error ? error.message : String(error)}`,
      { retryable: true }
    ));
  }
}

function updateAccessTokenInCache(
  session: SessionState,
  resource: RefreshResource,
  tokenResponse: TokenResponse,
  cacheInfo: MsalCacheInfo,
): void {
  const primaryOrigin = getOutlookOrigin(session);
  let targetOrigin = session.origins.find(o => o.origin === primaryOrigin);
  if (!targetOrigin && session.origins.length > 0) targetOrigin = session.origins[0];
  if (!targetOrigin) return;

  const now = Math.floor(Date.now() / 1000);
  const target = tokenResponse.scope || RESOURCE_SCOPES[resource].scopes;
  const key = `${cacheInfo.homeAccountId}-${cacheInfo.environment}-accesstoken-${cacheInfo.clientId}-${cacheInfo.tenantId}-${target.toLowerCase()}`;

  const entry: MsalAccessToken = {
    credentialType: 'AccessToken',
    homeAccountId: cacheInfo.homeAccountId,
    environment: cacheInfo.environment,
    clientId: cacheInfo.clientId,
    realm: cacheInfo.tenantId,
    tokenType: tokenResponse.token_type || 'Bearer',
    target,
    secret: tokenResponse.access_token,
    expiresOn: String(now + tokenResponse.expires_in),
    extendedExpiresOn: String(now + (tokenResponse.ext_expires_in ?? tokenResponse.expires_in)),
    cachedAt: String(now),
  };

  const existing = targetOrigin.localStorage.find(item => item.name === key);
  if (existing) {
    existing.value = JSON.stringify(entry);
  } else {
    targetOrigin.localStorage.push({ name: key, value: JSON.stringify(entry) });
  }

  if (tokenResponse.refresh_token) {
    for (const orig of session.origins) {
      for (const item of orig.localStorage) {
        try {
          const parsed = JSON.parse(item.value);
          if (parsed.credentialType === 'RefreshToken') {
            parsed.secret = tokenResponse.refresh_token;
            parsed.lastUpdatedAt = String(Date.now());
            item.value = JSON.stringify(parsed);
          }
        } catch {
          continue;
        }
      }
    }
  }
}

export async function refreshTokensViaHttp(
  resources: RefreshResource[] = ['graph', 'substrate'],
): Promise<Result<void>> {
  const state = readSessionState();
  if (!state) {
    return err(createError(ErrorCode.AUTH_REQUIRED, 'No session state found for refresh.'));
  }

  const { cacheInfo, missing } = extractMsalInfo(state);
  if (!cacheInfo) {
    return err(createError(ErrorCode.AUTH_EXPIRED, `Cannot refresh tokens: missing ${missing}`));
  }

  const origin = getOutlookOrigin(state);

  for (const res of resources) {
    log.debug('token-refresh', `Refreshing ${RESOURCE_SCOPES[res].label}...`);
    const result = await refreshAccessToken(
      cacheInfo.tenantId,
      cacheInfo.clientId,
      cacheInfo.refreshToken,
      RESOURCE_SCOPES[res].scopes,
      origin,
    );

    if (!result.ok) {
      log.warn('token-refresh', `Failed refreshing ${res}: ${result.error.message}`);
      return err(result.error);
    }

    updateAccessTokenInCache(state, res, result.value, cacheInfo);
  }

  writeSessionState(state);
  clearTokenCache();
  log.info('token-refresh', 'Tokens refreshed successfully via HTTP.');
  return ok(undefined);
}
