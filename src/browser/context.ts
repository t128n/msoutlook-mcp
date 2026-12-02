/**
 * Playwright browser context management for Outlook.
 */

import { chromium, firefox, type BrowserContext, type Page } from 'playwright';
import * as fs from 'fs';
import * as path from 'path';
import {
  ensureConfigDir,
  CONFIG_DIR,
  writeSessionState,
  clearTokenCache,
  readSessionState,
} from '../auth/session-store.js';
import { extractGraphToken, extractSubstrateToken, extractOutlookServiceToken } from '../auth/token-extractor.js';
import { decryptStorageState } from '../auth/msal-cache-crypto.js';
import * as log from '../utils/logger.js';

export interface BrowserManager {
  context: BrowserContext;
  page: Page;
}

const BROWSER_PROFILE_DIR = path.join(CONFIG_DIR, 'browser-profile');
const FIREFOX_PROFILE_DIR = path.join(CONFIG_DIR, 'browser-profile-firefox');

const recoveryProfiles = new WeakMap<BrowserContext, { name: string; discardOnClose: boolean }>();

export type BrowserChoice = 'chrome' | 'msedge' | 'firefox';
const BROWSER_CHOICES: readonly BrowserChoice[] = ['chrome', 'msedge', 'firefox'];

export function getBrowserChoice(): BrowserChoice {
  const requested = process.env.OUTLOOK_BROWSER?.trim().toLowerCase();
  if (requested && (BROWSER_CHOICES as readonly string[]).includes(requested)) {
    return requested as BrowserChoice;
  }
  return process.platform === 'win32' ? 'msedge' : 'chrome';
}

export async function createBrowserContext(
  { headless = true, freshProfile = false }: { headless?: boolean; freshProfile?: boolean } = {}
): Promise<BrowserManager> {
  ensureConfigDir();

  const browser = getBrowserChoice();
  const isFirefox = browser === 'firefox';

  const defaultDir = isFirefox ? FIREFOX_PROFILE_DIR : BROWSER_PROFILE_DIR;
  const prefix = `recovery-${browser}-`;
  const savedProfile = readSessionState()?.browserProfile;
  let profileDir = defaultDir;
  if (typeof savedProfile === 'string' && new RegExp(`^${prefix}[a-zA-Z0-9]{6}$`).test(savedProfile)) {
    profileDir = path.join(CONFIG_DIR, savedProfile);
  }
  if (freshProfile) profileDir = fs.mkdtempSync(path.join(CONFIG_DIR, prefix));

  try {
    const options = {
      headless,
      viewport: { width: 1280, height: 800 },
      acceptDownloads: false,
    };
    const context = isFirefox
      ? await firefox.launchPersistentContext(profileDir, options)
      : await chromium.launchPersistentContext(profileDir, { ...options, channel: browser });

    const page = context.pages()[0] ?? await context.newPage();

    if (profileDir !== defaultDir) {
      recoveryProfiles.set(context, { name: path.basename(profileDir), discardOnClose: freshProfile });
    }
    return { context, page };
  } catch (error) {
    if (freshProfile) fs.rmSync(profileDir, { recursive: true, force: true });
    throw error;
  }
}

export async function saveAuthenticatedSession(context: BrowserContext, allowPartial = false): Promise<boolean> {
  const state = await context.storageState();
  const stats = decryptStorageState(state);
  if (stats.encrypted > 0) {
    log.debug('browser', `MSAL cache entries: ${stats.encrypted} encrypted, ${stats.decrypted} decrypted`);
  }

  const hasToken = extractGraphToken(state) || extractSubstrateToken(state) || (allowPartial && extractOutlookServiceToken(state));
  if (!hasToken) return false;

  const profile = recoveryProfiles.get(context);
  writeSessionState({ ...state, browserProfile: profile?.name });
  if (profile) profile.discardOnClose = false;
  clearTokenCache();
  return true;
}

export async function closeBrowser(manager: BrowserManager): Promise<void> {
  await manager.context.close();
  const profile = recoveryProfiles.get(manager.context);
  if (profile?.discardOnClose) fs.rmSync(path.join(CONFIG_DIR, profile.name), { recursive: true, force: true });
}
