/**
 * Secure session state storage for msoutlook-mcp.
 */

import * as fs from 'fs';
import * as path from 'path';
import { encrypt, decrypt } from './crypto.js';
import { decryptStorageState } from './msal-cache-crypto.js';
import { getConfigDir, OUTLOOK_HOSTS } from '../constants.js';
import * as log from '../utils/logger.js';

export const CONFIG_DIR = getConfigDir();
export const SESSION_STATE_PATH = path.join(CONFIG_DIR, 'session-state.json');
export const TOKEN_CACHE_PATH = path.join(CONFIG_DIR, 'token-cache.json');

const SECURE_FILE_MODE = 0o600;

export function ensureConfigDir(): void {
  fs.mkdirSync(CONFIG_DIR, { recursive: true, mode: 0o700 });
}

export interface SessionState {
  browserProfile?: string;
  cookies: Array<{
    name: string;
    value: string;
    domain?: string;
    path?: string;
    expires?: number;
    httpOnly?: boolean;
    secure?: boolean;
    sameSite?: 'Strict' | 'Lax' | 'None';
  }>;
  origins: Array<{
    origin: string;
    localStorage: Array<{ name: string; value: string }>;
  }>;
}

export interface TokenCache {
  graphToken?: string;
  graphTokenExpiry?: number;
  substrateToken?: string;
  substrateTokenExpiry?: number;
  extractedAt?: number;
}

let inMemoryTokenCache: TokenCache | null = null;

function writeSecure(filePath: string, data: unknown): void {
  const json = JSON.stringify(data, null, 2);
  const encrypted = encrypt(json);
  fs.writeFileSync(filePath, JSON.stringify(encrypted, null, 2), {
    mode: SECURE_FILE_MODE,
    encoding: 'utf8',
  });
}

function readSecure<T>(filePath: string): T | null {
  if (!fs.existsSync(filePath)) return null;
  try {
    return JSON.parse(decrypt(JSON.parse(fs.readFileSync(filePath, 'utf8')))) as T;
  } catch (error) {
    log.error('session-store', `Failed to read ${filePath}: ${error instanceof Error ? error.message : error}`);
    return null;
  }
}

export function hasSessionState(): boolean {
  return fs.existsSync(SESSION_STATE_PATH);
}

export function readSessionState(): SessionState | null {
  const state = readSecure<SessionState>(SESSION_STATE_PATH);
  if (state) decryptStorageState(state);
  return state;
}

export function writeSessionState(state: SessionState): void {
  ensureConfigDir();
  writeSecure(SESSION_STATE_PATH, state);
}

export function clearSessionState(): void {
  if (fs.existsSync(SESSION_STATE_PATH)) {
    fs.unlinkSync(SESSION_STATE_PATH);
  }
}

export function clearAllLocalData(): void {
  fs.rmSync(CONFIG_DIR, { recursive: true, force: true });
}

export function clearTokenCache(): void {
  inMemoryTokenCache = null;
  if (fs.existsSync(TOKEN_CACHE_PATH)) {
    fs.unlinkSync(TOKEN_CACHE_PATH);
  }
}

export function readTokenCache(): TokenCache | null {
  if (inMemoryTokenCache) return inMemoryTokenCache;
  inMemoryTokenCache = readSecure<TokenCache>(TOKEN_CACHE_PATH);
  return inMemoryTokenCache;
}

export function writeTokenCache(cache: TokenCache): void {
  ensureConfigDir();
  inMemoryTokenCache = cache;
  writeSecure(TOKEN_CACHE_PATH, cache);
}

export function getOutlookOrigin(state?: SessionState): string {
  const s = state ?? readSessionState();
  if (s) {
    for (const host of OUTLOOK_HOSTS) {
      const origin = `https://${host}`;
      if (s.origins.some(o => o.origin === origin)) return origin;
    }
  }
  return 'https://outlook.cloud.microsoft';
}
