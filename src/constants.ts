/**
 * Shared constants for msoutlook-mcp.
 */

import * as os from 'os';
import * as path from 'path';

/** Primary URL for initial login. */
export const OUTLOOK_URL = 'https://outlook.cloud.microsoft/mail/';

/** Allowed Outlook web hosts. */
export const OUTLOOK_HOSTS: readonly string[] = [
  'outlook.cloud.microsoft',
  'outlook.office.com',
  'outlook.office365.com',
  'login.microsoftonline.com',
  'login.live.com',
];

/** Default fallback 1st-party SPA client ID (universal Office/Teams web client). */
export const DEFAULT_CLIENT_ID = '5e3ce6c0-2b1f-4285-8d4b-75ee78787346';

/** OAuth token scopes. */
export const SCOPES = {
  GRAPH: 'https://graph.microsoft.com/.default offline_access',
  SUBSTRATE: 'https://substrate.office.com/.default offline_access',
  OUTLOOK_SERVICE: 'https://outlook.office.com//.default offline_access',
};

/** Key derivation salt for session encryption. */
export const CREDENTIAL_SALT = 'outlook-mcp-credential-salt-v1';

/** User session config directory name. */
export const CONFIG_DIR_NAME = 'outlook-mcp-server';

/** Resolved config directory path. */
export function getConfigDir(): string {
  if (process.platform === 'win32') {
    const appData = process.env.APPDATA || path.join(os.homedir(), 'AppData', 'Roaming');
    return path.join(appData, CONFIG_DIR_NAME);
  }
  return path.join(os.homedir(), `.${CONFIG_DIR_NAME}`);
}

/** Timing thresholds. */
export const LOGIN_TIMEOUT_MS = 5 * 60 * 1000;
export const TOKEN_REFRESH_THRESHOLD_MS = 5 * 60 * 1000; // Refresh 5 mins before expiry
export const OVERLAY_STEP_PAUSE_MS = 500;
export const OVERLAY_COMPLETE_PAUSE_MS = 1500;
