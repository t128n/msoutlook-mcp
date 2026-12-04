import type { AppPaths } from "../config/paths.js";
import type { Guardrails } from "../config/guardrails.js";
import type { McpError } from "../types/errors.js";
import { buildEnrichedErrorData } from "../diagnostics/index.js";

export type JsonSchema = Record<string, unknown>;

export interface ToolResponse {
  data: unknown;
  isError?: boolean;
}

export interface ToolDefinition {
  name: string;
  description: string;
  inputSchema: JsonSchema;
  handler: (args: Record<string, unknown>) => Promise<ToolResponse>;
}

export interface ToolContext {
  guardrails: Guardrails;
  paths: AppPaths;
  version: string;
  now: () => Date;
}

export class ToolArgumentError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "ToolArgumentError";
  }
}

export function ok(data: unknown): ToolResponse {
  return { data };
}

export function fail(
  code: string,
  message?: string,
  detail?: Record<string, unknown>,
  context?: { toolName?: string; version?: string; apiContext?: string },
): ToolResponse {
  return {
    data: buildEnrichedErrorData({
      code,
      message,
      detail,
      toolName: context?.toolName,
      version: context?.version,
      apiContext: context?.apiContext,
    }),
    isError: true,
  };
}

export function responseForError(
  e: unknown,
  context?: { toolName?: string; version?: string; apiContext?: string },
): ToolResponse {
  if (e instanceof ToolArgumentError) return fail("INVALID_ARGUMENT", e.message, undefined, context);
  if (e && typeof e === 'object' && 'code' in e && 'message' in e) {
    const err = e as McpError;
    return fail(
      err.code,
      err.message,
      {
        retryable: err.retryable,
        ...(err.retryAfterMs !== undefined ? { retryAfterMs: err.retryAfterMs } : {}),
        suggestions: err.suggestions,
      },
      context,
    );
  }
  return fail("INTERNAL_ERROR", e instanceof Error ? e.message : String(e), undefined, context);
}

export class ToolRegistry {
  private readonly tools = new Map<string, ToolDefinition>();
  private readonly version?: string;

  constructor(definitions: ToolDefinition[], options?: { version?: string }) {
    this.version = options?.version;
    for (const tool of definitions) {
      if (this.tools.has(tool.name)) throw new Error(`duplicate tool ${tool.name}`);
      this.tools.set(tool.name, tool);
    }
  }

  list(): { name: string; description: string; inputSchema: JsonSchema }[] {
    return [...this.tools.values()].map((tool) => ({
      name: tool.name,
      description: tool.description,
      inputSchema: tool.inputSchema,
    }));
  }

  has(name: string): boolean {
    return this.tools.has(name);
  }

  async call(name: string, args: Record<string, unknown> = {}): Promise<ToolResponse> {
    const tool = this.tools.get(name);
    const context = { toolName: name, version: this.version };
    if (!tool) return responseForError(new ToolArgumentError(`unknown tool "${name}"`), context);
    try {
      const response = await tool.handler(args);
      if (response.isError && response.data && typeof response.data === 'object' && 'error' in response.data) {
        const rawData = response.data as Record<string, unknown>;
        const { error, message, ...rest } = rawData;
        return fail(
          String(error),
          typeof message === 'string' ? message : undefined,
          rest,
          context,
        );
      }
      return response;
    } catch (e) {
      return responseForError(e, context);
    }
  }
}

export function tool(
  name: string,
  description: string,
  inputSchema: JsonSchema,
  handler: (args: Record<string, unknown>) => Promise<ToolResponse>,
): ToolDefinition {
  return { name, description, inputSchema, handler };
}
