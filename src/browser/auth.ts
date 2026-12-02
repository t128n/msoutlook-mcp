/**
 * Authentication handling for Microsoft Outlook.
 */

import type { Page, BrowserContext } from 'playwright';
import { saveAuthenticatedSession } from './context.js';
import {
  OUTLOOK_URL,
  OUTLOOK_HOSTS,
  LOGIN_TIMEOUT_MS,
  OVERLAY_STEP_PAUSE_MS,
  OVERLAY_COMPLETE_PAUSE_MS,
} from '../constants.js';
import * as log from '../utils/logger.js';

const PROGRESS_OVERLAY_ID = 'mcp-outlook-login-overlay';

type OverlayPhase = 'waiting' | 'complete' | 'error';

const OVERLAY_CONTENT: Record<OverlayPhase, { message: string; detail: string }> = {
  waiting: {
    message: 'Waiting for Outlook sign-in',
    detail: 'Complete sign-in if prompted. This window will close when Outlook is ready.',
  },
  complete: {
    message: 'All done!',
    detail: 'This window will close automatically.',
  },
  error: {
    message: 'Something went wrong',
    detail: 'Please try again or check console for details.',
  },
};

async function showLoginProgress(
  page: Page,
  phase: OverlayPhase,
  options: { pause?: boolean } = {}
): Promise<void> {
  const content = OVERLAY_CONTENT[phase];
  try {
    await page.evaluate(({ id, message, detail, complete, error }) => {
      const existing = document.getElementById(id);
      existing?.remove();

      const overlay = document.createElement('div');
      overlay.id = id;
      Object.assign(overlay.style, {
        position: 'fixed',
        inset: '16px 16px auto',
        zIndex: '999999',
        fontFamily: "'Segoe UI', system-ui, sans-serif",
      });

      const modal = document.createElement('div');
      Object.assign(modal.style, {
        background: '#0078d4',
        color: 'white',
        borderRadius: '8px',
        padding: '16px 24px',
        boxShadow: '0 4px 16px rgba(0,0,0,0.3)',
      });

      const title = document.createElement('h3');
      title.style.margin = '0 0 6px';
      title.textContent = (error ? '✕ ' : complete ? '✓ ' : '⋯ ') + message;

      const desc = document.createElement('p');
      desc.style.margin = '0';
      desc.style.fontSize = '13px';
      desc.textContent = detail;

      modal.appendChild(title);
      modal.appendChild(desc);
      overlay.appendChild(modal);
      document.documentElement.appendChild(overlay);
    }, {
      id: PROGRESS_OVERLAY_ID,
      message: content.message,
      detail: content.detail,
      complete: phase === 'complete',
      error: phase === 'error',
    });

    if (options.pause) {
      await page.waitForTimeout(phase === 'complete' ? OVERLAY_COMPLETE_PAUSE_MS : OVERLAY_STEP_PAUSE_MS);
    }
  } catch {
    // Cosmetic overlay failure ignored
  }
}

export function isOutlookUrl(url: string): boolean {
  try {
    const parsed = new URL(url);
    return parsed.protocol === 'https:' && OUTLOOK_HOSTS.includes(parsed.host);
  } catch {
    return false;
  }
}

export class StaleOutlookSession extends Error {}
export class OutlookLoginTimeout extends Error {}

export async function ensureAuthenticated(
  page: Page,
  context: BrowserContext,
  onProgress?: (message: string) => void,
  showOverlay = true,
  headless = false,
  deadline = Date.now() + LOGIN_TIMEOUT_MS,
): Promise<void> {
  const logger = onProgress ?? ((message: string) => log.info('auth', message));
  logger('Navigating to Outlook Web...');

  const stopAt = headless ? Math.min(deadline, Date.now() + 25_000) : deadline;
  const remaining = stopAt - Date.now();
  if (remaining > 0) {
    await page.goto(OUTLOOK_URL, { waitUntil: 'commit', timeout: Math.min(30_000, remaining) });
  }

  logger(headless ? 'Waiting for Outlook credentials...' : 'Complete sign-in in the browser if prompted.');

  while (Date.now() < stopAt) {
    if (isOutlookUrl(page.url())) {
      if (showOverlay) await showLoginProgress(page, 'waiting');
      if (await saveAuthenticatedSession(context, !headless)) {
        logger('Outlook session state saved.');
        if (showOverlay) await showLoginProgress(page, 'complete', { pause: true });
        return;
      }
    }
    await page.waitForTimeout(1000);
  }

  if (headless) {
    throw new StaleOutlookSession('Silent SSO timed out.');
  }
  throw new OutlookLoginTimeout('Login timed out.');
}
