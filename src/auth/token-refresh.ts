/**
 * Token refresh orchestrator (HTTP-first with headless browser fallback).
 */

import { refreshTokensViaHttp, type RefreshResource } from './token-refresh-http.js';
import {
  extractGraphToken,
  extractOutlookServiceToken,
  extractSubstrateToken,
} from './token-extractor.js';
import { clearTokenCache } from './session-store.js';
import { createBrowserContext, closeBrowser } from '../browser/context.js';
import { ensureAuthenticated } from '../browser/auth.js';
import { ErrorCode, createError, type McpError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';
import * as log from '../utils/logger.js';

let refreshLock: Promise<Result<void>> | null = null;

function hasAnyCoreToken(): boolean {
  return Boolean(extractOutlookServiceToken() || extractGraphToken() || extractSubstrateToken());
}

export async function refreshCoreTokens(): Promise<Result<void>> {
  if (refreshLock) return refreshLock;

  refreshLock = (async () => {
    // 1. Try HTTP refresh (instant, browserless)
    const httpResult = await refreshTokensViaHttp(['outlook', 'graph', 'substrate']);
    if (httpResult.ok && hasAnyCoreToken()) {
      return ok(undefined);
    }

    const httpFailure = httpResult.ok
      ? 'HTTP refresh succeeded but tokens not found'
      : httpResult.error.message;
    log.warn('token-refresh', `HTTP refresh failed, falling back to headless browser: ${httpFailure}`);

    // 2. Try headless browser SSO fallback
    const browserResult = await refreshViaHeadlessBrowser();
    if (browserResult.ok) return browserResult;

    return err(createError(
      ErrorCode.AUTH_EXPIRED,
      `Token refresh failed. Please call outlook_login to sign in.\nDetails: ${browserResult.error.message}`,
      { suggestions: ['Call outlook_login to authenticate with Microsoft Outlook.'] }
    ));
  })().finally(() => {
    refreshLock = null;
  });

  return refreshLock;
}

export async function refreshViaHeadlessBrowser(): Promise<Result<void>> {
  let manager: Awaited<ReturnType<typeof createBrowserContext>> | null = null;
  try {
    manager = await createBrowserContext({ headless: true });
    await ensureAuthenticated(manager.page, manager.context, msg => log.debug('token-refresh', msg), false, true);
    await closeBrowser(manager);
    manager = null;
    clearTokenCache();

    if (!hasAnyCoreToken()) {
      return err(createError(ErrorCode.AUTH_EXPIRED, 'Browser refresh yielded no usable tokens.'));
    }
    return ok(undefined);
  } catch (error) {
    if (manager) await closeBrowser(manager).catch(() => {});
    return err(createError(
      ErrorCode.AUTH_EXPIRED,
      `Browser headless SSO failed: ${error instanceof Error ? error.message : String(error)}`
    ));
  }
}
