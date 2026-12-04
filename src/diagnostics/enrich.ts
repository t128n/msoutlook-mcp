import { ErrorCode } from '../types/errors.js';
import { getDiagnosticMetadata } from './catalog.js';
import { redactString, redactValue } from './redact.js';

const ERROR_CODE_MAP: Record<string, ErrorCode> = {
  RECIPIENTS_NOT_ALLOWED: ErrorCode.GUARDRAIL_BLOCKED,
  RECIPIENTS_NOT_ALLOWED_AT_SEND: ErrorCode.GUARDRAIL_BLOCKED,
  FROM_MAILBOX_NOT_ALLOWED: ErrorCode.GUARDRAIL_BLOCKED,
  CONFIRM_REQUIRED: ErrorCode.GUARDRAIL_BLOCKED,
  ALLOW_SEND_DISABLED: ErrorCode.GUARDRAIL_BLOCKED,
  INVALID_ARGUMENT: ErrorCode.INVALID_INPUT,
  LOGIN_FAILED: ErrorCode.BROWSER_ERROR,
  INTERNAL_ERROR: ErrorCode.UNKNOWN,
};

const KNOWN_ERROR_CODES = new Set<string>(Object.values(ErrorCode));

export function resolveDiagnosticCode(code: string): ErrorCode {
  if (KNOWN_ERROR_CODES.has(code)) {
    return code as ErrorCode;
  }
  return ERROR_CODE_MAP[code] ?? ErrorCode.UNKNOWN;
}

export const ISSUE_REPOSITORY = 't128n/msoutlook-mcp';

export interface ReportIssuePayload {
  repository: string;
  instructions: string;
  template: string;
  newIssueUrl: string;
}

export interface EnrichErrorOptions {
  code: string;
  message?: string;
  detail?: Record<string, unknown>;
  toolName?: string;
  version?: string;
  apiContext?: string;
}

function buildReportIssue(params: {
  diagnosticCode: ErrorCode;
  rawCode: string;
  redactedMessage: string;
  toolName?: string;
  version?: string;
  apiContext?: string;
}): ReportIssuePayload {
  const toolLabel = params.toolName ? redactString(params.toolName) : 'unknown';
  const versionLabel = params.version ? redactString(params.version) : 'unknown';
  const apiLabel = params.apiContext ? redactString(params.apiContext) : 'unspecified';
  const codeLabel =
    params.rawCode !== params.diagnosticCode
      ? `${params.diagnosticCode} (${params.rawCode})`
      : params.diagnosticCode;

  const template = [
    `### Diagnostic Report`,
    `- **Diagnostic Code:** \`${codeLabel}\``,
    `- **Tool:** \`${toolLabel}\``,
    `- **Version:** \`${versionLabel}\``,
    `- **API Context:** ${apiLabel}`,
    `- **Node:** \`${process.version}\``,
    '',
    '### Redacted Error Summary',
    '```',
    params.redactedMessage,
    '```',
    '',
    '### Steps to Reproduce',
    '1. ',
    '',
    '### Additional Context (Sanitized)',
    '_Do not include OAuth/bearer tokens, cookies, email addresses, message subjects/bodies, or tenant/user IDs._',
  ].join('\n');

  const shortSummary = params.redactedMessage.split(/\r?\n/, 1)[0]?.slice(0, 80) || params.diagnosticCode;
  const title = `[${params.diagnosticCode}] ${params.toolName ? `${toolLabel}: ` : ''}${shortSummary}`;

  const url = new URL(`https://github.com/${ISSUE_REPOSITORY}/issues/new`);
  url.searchParams.set('title', title);
  url.searchParams.set('body', template);

  return {
    repository: ISSUE_REPOSITORY,
    instructions:
      `Please report this issue at ${ISSUE_REPOSITORY} using the pre-filled template or newIssueUrl. ` +
      'Do not include sensitive details such as OAuth/bearer tokens, cookies, email addresses, message subjects/bodies, or tenant/user IDs.',
    template,
    newIssueUrl: url.toString(),
  };
}

export function buildEnrichedErrorData(options: EnrichErrorOptions): Record<string, unknown> {
  const diagnosticCode = resolveDiagnosticCode(options.code);
  const meta = getDiagnosticMetadata(diagnosticCode);

  const redactedDetail = options.detail ? redactValue(options.detail) : {};
  const rawMessage = options.message ?? meta.why;
  const redactedMessage = redactString(rawMessage);

  const retryable =
    typeof redactedDetail.retryable === 'boolean' ? redactedDetail.retryable : meta.retryable;

  const suggestions =
    Array.isArray(redactedDetail.suggestions) && redactedDetail.suggestions.length > 0
      ? redactedDetail.suggestions.map((s) => (typeof s === 'string' ? redactString(s) : String(s)))
      : meta.suggestions;

  const apiContext =
    options.apiContext ??
    (typeof redactedDetail.apiContext === 'string' ? redactedDetail.apiContext : undefined);

  const reportIssue = meta.reportable
    ? buildReportIssue({
        diagnosticCode,
        rawCode: options.code,
        redactedMessage,
        toolName: options.toolName,
        version: options.version,
        apiContext,
      })
    : undefined;

  return {
    ...redactedDetail,
    error: options.code,
    message: redactedMessage,
    docsUrl: meta.docsUrl,
    retryable,
    suggestions,
    ...(reportIssue ? { reportIssue } : {}),
  };
}
