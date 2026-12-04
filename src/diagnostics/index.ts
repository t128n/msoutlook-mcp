export {
  DIAGNOSTIC_CODES,
  DIAGNOSTIC_DOCS_BASE,
  createDiagnostic,
  diagnostics,
  getDiagnosticMetadata,
  type DiagnosticData,
  type DiagnosticMetadata,
} from './catalog.js';
export {
  ISSUE_REPOSITORY,
  buildEnrichedErrorData,
  resolveDiagnosticCode,
  type DiagnosticContext,
  type EnrichErrorOptions,
  type ReportIssuePayload,
} from './enrich.js';
export { redactString, redactValue } from './redact.js';
