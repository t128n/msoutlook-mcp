import { ErrorCode } from '../types/errors.js';
import { createDiagnostic, getDiagnosticMetadata } from './catalog.js';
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

export interface DiagnosticContext {
  toolName?: string;
  version?: string;
  apiContext?: string;
}

export interface EnrichErrorOptions extends DiagnosticContext {
  code: string;
  message?: string;
  detail?: Record<string, unknown>;
}

const BUG_REPORT_TEMPLATE = 'bug_report.yml';

function resolveApiBackendOption(apiContext?: string): string {
  if (!apiContext) return 'Unknown';
  if (/exchange\s*rest/i.test(apiContext)) return 'Exchange REST v2.0';
  if (/graph/i.test(apiContext)) return 'Microsoft Graph v1.0';
  if (/substrate/i.test(apiContext)) return 'Substrate';
  if (/playwright|outlook\s*web|browser/i.test(apiContext)) return 'Outlook Web Playwright';
  return 'Unknown';
}

function buildReportIssue(
  params: DiagnosticContext & {
    diagnosticCode: ErrorCode;
    rawCode: string;
    redactedMessage: string;
  }
): ReportIssuePayload {
  const toolLabel = params.toolName ? redactString(params.toolName) : 'unknown';
  const versionLabel = params.version ? redactString(params.version) : 'unknown';
  const apiLabel = params.apiContext ? redactString(params.apiContext) : 'unspecified';
  const apiBackend = resolveApiBackendOption(params.apiContext);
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

  const errorDetails = [
    `Code: ${codeLabel}`,
    ...(params.apiContext ? [`API Context: ${apiLabel}`] : []),
    `Message: ${params.redactedMessage}`,
  ].join('\n');

  const environment = [
    `- msoutlook-mcp version: ${versionLabel}`,
    `- Node.js version: ${process.version}`,
    `- OS: ${process.platform} (${process.arch})`,
  ].join('\n');

  const url = new URL(`https://github.com/${ISSUE_REPOSITORY}/issues/new`);
  url.searchParams.set('template', BUG_REPORT_TEMPLATE);
  url.searchParams.set('title', title);
  url.searchParams.set('diagnostic_code', params.diagnosticCode);
  url.searchParams.set('tool_name', toolLabel);
  url.searchParams.set('api_backend', apiBackend);
  url.searchParams.set('error_details', errorDetails);
  url.searchParams.set('environment', environment);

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
  const resolvedCode = resolveDiagnosticCode(options.code);
  const meta = getDiagnosticMetadata(resolvedCode);

  const redactedDetail = options.detail ? redactValue(options.detail) : {};
  const rawMessage = options.message ?? meta.why;
  const redactedMessage = redactString(rawMessage);
  const diagnostic = createDiagnostic(resolvedCode, { detail: redactedMessage });

  const retryable =
    typeof redactedDetail.retryable === 'boolean'
      ? redactedDetail.retryable
      : diagnostic.data.retryable;

  const suggestions =
    Array.isArray(redactedDetail.suggestions) && redactedDetail.suggestions.length > 0
      ? redactedDetail.suggestions.map((s) => (typeof s === 'string' ? redactString(s) : String(s)))
      : diagnostic.data.suggestions;

  const apiContext =
    options.apiContext ??
    (typeof redactedDetail.apiContext === 'string' ? redactedDetail.apiContext : undefined);

  const reportIssue = diagnostic.data.reportable
    ? buildReportIssue({
        diagnosticCode: resolvedCode,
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
    docsUrl: diagnostic.docs,
    retryable,
    suggestions,
    ...(reportIssue ? { reportIssue } : {}),
  };
}
