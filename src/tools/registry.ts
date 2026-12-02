import type { AppPaths } from "../config/paths.js";
import type { Guardrails } from "../config/guardrails.js";
import type { McpError } from "../types/errors.js";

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

export function fail(code: string, message?: string, detail?: Record<string, unknown>): ToolResponse {
  return {
    data: { error: code, ...(message ? { message } : {}), ...(detail ?? {}) },
    isError: true,
  };
}

export function responseForError(e: unknown): ToolResponse {
  if (e instanceof ToolArgumentError) return fail("INVALID_ARGUMENT", e.message);
  if (e && typeof e === 'object' && 'code' in e && 'message' in e) {
    const err = e as McpError;
    return fail(err.code, err.message, {
      retryable: err.retryable,
      suggestions: err.suggestions,
    });
  }
  return fail("INTERNAL_ERROR", e instanceof Error ? e.message : String(e));
}

export class ToolRegistry {
  private readonly tools = new Map<string, ToolDefinition>();

  constructor(definitions: ToolDefinition[]) {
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
    if (!tool) return responseForError(new ToolArgumentError(`unknown tool "${name}"`));
    try {
      return await tool.handler(args);
    } catch (e) {
      return responseForError(e);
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
