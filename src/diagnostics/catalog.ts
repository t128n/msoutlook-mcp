import { defineDiagnostics, type Diagnostic } from 'nostics';
import { ErrorCode } from '../types/errors.js';
import { redactString, redactValue } from './redact.js';

export const DIAGNOSTIC_DOCS_BASE = 'https://t128n.github.io/msoutlook-mcp/reference/errors/#';

export interface DiagnosticData extends Record<string, unknown> {
  retryable: boolean;
  reportable: boolean;
  suggestions: string[];
}

export interface DiagnosticMetadata {
  code: ErrorCode;
  docsUrl: string;
  why: string;
  fix: string;
  retryable: boolean;
  reportable: boolean;
  suggestions: string[];
}

interface CatalogEntry {
  why: string;
  fix: string;
  retryable: boolean;
  reportable: boolean;
  suggestions: string[];
}

const CATALOG_ENTRIES: Record<ErrorCode, CatalogEntry> = {
  [ErrorCode.AUTH_REQUIRED]: {
    why: 'Authentication is required because no valid Outlook, Graph, or Substrate session token is available.',
    fix: 'Call outlook_login to authenticate with Microsoft Outlook and persist a session.',
    retryable: false,
    reportable: false,
    suggestions: ['Call outlook_login to authenticate with Microsoft Outlook.'],
  },
  [ErrorCode.AUTH_EXPIRED]: {
    why: 'The cached authentication session or OAuth token has expired or been rejected (HTTP 401).',
    fix: 'Call outlook_login to refresh or re-establish your Microsoft Outlook session.',
    retryable: false,
    reportable: false,
    suggestions: ['Call outlook_login to authenticate with Microsoft Outlook.'],
  },
  [ErrorCode.ACCESS_DENIED]: {
    why: 'Microsoft Outlook rejected the request due to insufficient permissions or tenant policy (HTTP 403).',
    fix: 'Verify account permissions for the target mailbox, folder, or calendar and re-authenticate if needed.',
    retryable: false,
    reportable: false,
    suggestions: [
      'Verify you have permission to access the requested mailbox or resource.',
      'Call outlook_login if your session permissions recently changed.',
    ],
  },
  [ErrorCode.RATE_LIMITED]: {
    why: 'Microsoft APIs throttled the request because too many requests were sent in a short window (HTTP 429).',
    fix: 'Wait for the Retry-After interval before retrying and reduce request frequency.',
    retryable: true,
    reportable: false,
    suggestions: ['Wait before retrying.', 'Reduce request frequency.'],
  },
  [ErrorCode.NOT_FOUND]: {
    why: 'The requested email, event, contact, folder, or attachment could not be found (HTTP 404).',
    fix: 'Verify the entry ID or search query and confirm the item still exists.',
    retryable: false,
    reportable: false,
    suggestions: ['Verify the ID or search query and ensure the item exists.'],
  },
  [ErrorCode.INVALID_INPUT]: {
    why: 'The tool arguments or request payload failed validation or were rejected by the server (HTTP 400/422).',
    fix: 'Check the tool parameter schema, required fields, and value constraints.',
    retryable: false,
    reportable: false,
    suggestions: ['Check the input arguments and parameter constraints.'],
  },
  [ErrorCode.API_ERROR]: {
    why: 'An upstream Microsoft API (Exchange REST, Graph, or Substrate) returned an unexpected server error.',
    fix: 'Retry the operation; if the error persists, report the diagnostic to t128n/msoutlook-mcp.',
    retryable: true,
    reportable: true,
    suggestions: [
      'Retry the request in case of a transient upstream outage.',
      'If persistent, file a bug report using the provided template.',
    ],
  },
  [ErrorCode.API_SCHEMA_CHANGED]: {
    why: 'The upstream Microsoft API response did not match the expected contract or schema.',
    fix: 'Report this schema/contract drift to t128n/msoutlook-mcp so the client parser can be updated.',
    retryable: false,
    reportable: true,
    suggestions: [
      'Do not retry repeatedly; the upstream response shape likely changed.',
      'File a bug report at t128n/msoutlook-mcp with the redacted diagnostic template.',
    ],
  },
  [ErrorCode.BROWSER_ERROR]: {
    why: 'Playwright browser automation failed while authenticating or interacting with Outlook Web.',
    fix: 'Check local browser/Playwright installation and retry; if persistent, report the issue.',
    retryable: false,
    reportable: true,
    suggestions: [
      'Verify Playwright Chromium is installed and Outlook Web is reachable.',
      'If persistent, file a bug report using the provided template.',
    ],
  },
  [ErrorCode.NETWORK_ERROR]: {
    why: 'A network connectivity or transport error prevented reaching Microsoft Outlook endpoints.',
    fix: 'Check internet/VPN/proxy connectivity and retry the request.',
    retryable: true,
    reportable: true,
    suggestions: [
      'Check network connectivity, DNS, and proxy settings.',
      'Retry the operation; report if it persists across healthy networks.',
    ],
  },
  [ErrorCode.TIMEOUT]: {
    why: 'The request or browser operation exceeded the configured timeout.',
    fix: 'Retry the operation or reduce the requested page size / date range.',
    retryable: true,
    reportable: false,
    suggestions: ['Retry the operation.', 'Reduce limit/page size or narrow the query.'],
  },
  [ErrorCode.GUARDRAIL_BLOCKED]: {
    why: 'A safety guardrail (allow_send, recipient allowlist, shared_mailboxes, or confirm=true) blocked this write.',
    fix: 'Update config.json guardrails/allowlist or pass confirm=true when intentionally sending.',
    retryable: false,
    reportable: false,
    suggestions: ['Check recipient allowlist or set confirm=true / allow-send config.'],
  },
  [ErrorCode.UNKNOWN]: {
    why: 'An unexpected or unclassified error occurred inside msoutlook-mcp.',
    fix: 'Inspect the diagnostic details and report the issue to t128n/msoutlook-mcp if reproducible.',
    retryable: false,
    reportable: true,
    suggestions: [
      'Verify input arguments and try again.',
      'If reproducible, file a bug report using the provided template.',
    ],
  },
};

function makeCodeDefinition(code: ErrorCode) {
  const entry = CATALOG_ENTRIES[code];
  return {
    why: (p?: { detail?: string }) => (p?.detail ? `${entry.why} (${p.detail})` : entry.why),
    fix: entry.fix,
    data: (): DiagnosticData => ({
      retryable: entry.retryable,
      reportable: entry.reportable,
      suggestions: [...entry.suggestions],
    }),
  };
}

export const diagnostics = defineDiagnostics({
  docsBase: (code) => `${DIAGNOSTIC_DOCS_BASE}${String(code).toLowerCase()}`,
  codes: {
    AUTH_REQUIRED: makeCodeDefinition(ErrorCode.AUTH_REQUIRED),
    AUTH_EXPIRED: makeCodeDefinition(ErrorCode.AUTH_EXPIRED),
    ACCESS_DENIED: makeCodeDefinition(ErrorCode.ACCESS_DENIED),
    RATE_LIMITED: makeCodeDefinition(ErrorCode.RATE_LIMITED),
    NOT_FOUND: makeCodeDefinition(ErrorCode.NOT_FOUND),
    INVALID_INPUT: makeCodeDefinition(ErrorCode.INVALID_INPUT),
    API_ERROR: makeCodeDefinition(ErrorCode.API_ERROR),
    API_SCHEMA_CHANGED: makeCodeDefinition(ErrorCode.API_SCHEMA_CHANGED),
    BROWSER_ERROR: makeCodeDefinition(ErrorCode.BROWSER_ERROR),
    NETWORK_ERROR: makeCodeDefinition(ErrorCode.NETWORK_ERROR),
    TIMEOUT: makeCodeDefinition(ErrorCode.TIMEOUT),
    GUARDRAIL_BLOCKED: makeCodeDefinition(ErrorCode.GUARDRAIL_BLOCKED),
    UNKNOWN: makeCodeDefinition(ErrorCode.UNKNOWN),
  },
});

export const DIAGNOSTIC_CODES = Object.keys(CATALOG_ENTRIES) as ErrorCode[];

export function getDiagnosticMetadata(code: ErrorCode): DiagnosticMetadata {
  const entry = CATALOG_ENTRIES[code] ?? CATALOG_ENTRIES[ErrorCode.UNKNOWN];
  const resolvedCode = code in CATALOG_ENTRIES ? code : ErrorCode.UNKNOWN;
  return {
    code: resolvedCode,
    docsUrl: `${DIAGNOSTIC_DOCS_BASE}${resolvedCode.toLowerCase()}`,
    why: entry.why,
    fix: entry.fix,
    retryable: entry.retryable,
    reportable: entry.reportable,
    suggestions: [...entry.suggestions],
  };
}

export function createDiagnostic(
  code: ErrorCode,
  options: { detail?: string; cause?: unknown } = {}
): Diagnostic<DiagnosticData, `${ErrorCode}`> {
  const resolvedCode = code in CATALOG_ENTRIES ? code : ErrorCode.UNKNOWN;
  const handle = diagnostics[resolvedCode];
  const redactedDetail = options.detail ? redactString(options.detail) : undefined;
  const redactedCause = options.cause !== undefined ? redactValue(options.cause) : undefined;
  return handle({
    ...(redactedDetail ? { detail: redactedDetail } : {}),
    ...(redactedCause !== undefined ? { cause: redactedCause } : {}),
  });
}
