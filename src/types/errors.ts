/**
 * Error taxonomy for MCP operations.
 */

export enum ErrorCode {
  AUTH_REQUIRED = 'AUTH_REQUIRED',
  AUTH_EXPIRED = 'AUTH_EXPIRED',
  ACCESS_DENIED = 'ACCESS_DENIED',
  RATE_LIMITED = 'RATE_LIMITED',
  NOT_FOUND = 'NOT_FOUND',
  INVALID_INPUT = 'INVALID_INPUT',
  API_ERROR = 'API_ERROR',
  API_SCHEMA_CHANGED = 'API_SCHEMA_CHANGED',
  BROWSER_ERROR = 'BROWSER_ERROR',
  NETWORK_ERROR = 'NETWORK_ERROR',
  TIMEOUT = 'TIMEOUT',
  GUARDRAIL_BLOCKED = 'GUARDRAIL_BLOCKED',
  UNKNOWN = 'UNKNOWN',
}

export interface McpError {
  code: ErrorCode;
  message: string;
  retryable: boolean;
  retryAfterMs?: number;
  suggestions: string[];
}

export function createError(
  code: ErrorCode,
  message: string,
  options: {
    retryable?: boolean;
    retryAfterMs?: number;
    suggestions?: string[];
  } = {}
): McpError {
  return {
    code,
    message,
    retryable: options.retryable ?? isRetryableByDefault(code),
    retryAfterMs: options.retryAfterMs,
    suggestions: options.suggestions ?? getDefaultSuggestions(code),
  };
}

function isRetryableByDefault(code: ErrorCode): boolean {
  switch (code) {
    case ErrorCode.RATE_LIMITED:
    case ErrorCode.NETWORK_ERROR:
    case ErrorCode.TIMEOUT:
    case ErrorCode.API_ERROR:
      return true;
    default:
      return false;
  }
}

function getDefaultSuggestions(code: ErrorCode): string[] {
  switch (code) {
    case ErrorCode.AUTH_REQUIRED:
    case ErrorCode.AUTH_EXPIRED:
      return ['Call outlook_login to authenticate with Microsoft Outlook.'];
    case ErrorCode.RATE_LIMITED:
      return ['Wait before retrying.', 'Reduce request frequency.'];
    case ErrorCode.GUARDRAIL_BLOCKED:
      return ['Check recipient allowlist or set confirm=true / allow-send config.'];
    case ErrorCode.NOT_FOUND:
      return ['Verify the ID or search query and ensure the item exists.'];
    case ErrorCode.INVALID_INPUT:
      return ['Check the input arguments and parameter constraints.'];
    default:
      return ['Verify input arguments and try again.'];
  }
}

export function classifyHttpError(status: number, message?: string): ErrorCode {
  switch (status) {
    case 401:
      return ErrorCode.AUTH_EXPIRED;
    case 403:
      return ErrorCode.ACCESS_DENIED;
    case 404:
      return ErrorCode.NOT_FOUND;
    case 429:
      return ErrorCode.RATE_LIMITED;
    case 400:
    case 422:
      return ErrorCode.INVALID_INPUT;
    default:
      if (status >= 500) return ErrorCode.API_ERROR;
      if (
        message &&
        /schema|unexpected response shape|missing expected|invalid json|unexpected token/i.test(message)
      ) {
        return ErrorCode.API_SCHEMA_CHANGED;
      }
      if (message?.includes('timeout')) return ErrorCode.TIMEOUT;
      if (message?.includes('network') || message?.includes('ECONNRESET')) {
        return ErrorCode.NETWORK_ERROR;
      }
      return ErrorCode.UNKNOWN;
  }
}

export function extractRetryAfter(headers: Headers): number | undefined {
  const retryAfter = headers.get('Retry-After');
  if (!retryAfter) return undefined;
  const seconds = parseInt(retryAfter, 10);
  if (!isNaN(seconds)) return seconds * 1000;
  const date = Date.parse(retryAfter);
  if (!isNaN(date)) return Math.max(0, date - Date.now());
  return undefined;
}
