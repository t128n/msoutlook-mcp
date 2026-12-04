import { randomBytes } from "node:crypto";
import { readFileSync, rmSync, statSync } from "node:fs";
import { type AppPaths, ensurePrivateDir, writePrivateFile } from "./paths.js";

export const CONFIG_VERSION = 1;

export interface AppConfig {
  version: 1;
  allow_send: boolean;
}

export const DEFAULT_CONFIG: AppConfig = {
  version: CONFIG_VERSION,
  allow_send: false,
};

export class ConfigError extends Error {
  readonly hint: string | undefined;
  constructor(message: string, hint?: string) {
    super(message);
    this.name = "ConfigError";
    this.hint = hint;
  }
}

const object = (value: unknown): Record<string, unknown> => {
  if (!value || typeof value !== "object" || Array.isArray(value)) {
    throw new ConfigError("config must be a JSON object");
  }
  return value as Record<string, unknown>;
};

const boolean = (value: unknown, key: string, fallback: boolean): boolean => {
  if (value === undefined) return fallback;
  if (typeof value !== "boolean") throw new ConfigError(`config.${key} must be true or false`);
  return value;
};

export function validateConfig(input: unknown): AppConfig {
  const raw = object(input);
  const version = raw.version === undefined ? CONFIG_VERSION : raw.version;
  if (version !== CONFIG_VERSION) {
    throw new ConfigError(`unsupported config version ${String(version)}`, "Update msoutlook-mcp or run setup again.");
  }

  return {
    version: CONFIG_VERSION,
    allow_send: boolean(raw.allow_send, "allow_send", DEFAULT_CONFIG.allow_send),
  };
}

export function loadConfig(paths: AppPaths): AppConfig {
  let text: string;
  try {
    text = readFileSync(paths.configFile, "utf8");
  } catch (err) {
    if ((err as NodeJS.ErrnoException)?.code === "ENOENT") {
      saveConfig(paths, DEFAULT_CONFIG);
      return { ...DEFAULT_CONFIG };
    }
    throw new ConfigError(
      `failed to read config at ${paths.configFile}: ${err instanceof Error ? err.message : String(err)}`,
    );
  }
  let parsed: unknown;
  try {
    parsed = JSON.parse(text);
  } catch (e) {
    throw new ConfigError(`config is not valid JSON: ${e instanceof Error ? e.message : String(e)}`);
  }
  return validateConfig(parsed);
}

export function saveConfig(paths: AppPaths, config: AppConfig): void {
  ensurePrivateDir(paths.configDir);
  writePrivateFile(paths.configFile, JSON.stringify(config, null, 2) + "\n");
}

export function hasConfig(paths: AppPaths): boolean {
  try {
    statSync(paths.configFile);
    return true;
  } catch {
    return false;
  }
}

export function generateToken(): string {
  return randomBytes(32).toString("base64url");
}

/** Writes a new token, mode 0600, and returns it. */
export function writeToken(paths: AppPaths): string {
  const token = generateToken();
  ensurePrivateDir(paths.configDir);
  writePrivateFile(paths.tokenFile, token + "\n");
  return token;
}

export function readToken(paths: AppPaths): string {
  let text: string;
  try {
    text = readFileSync(paths.tokenFile, "utf8").trim();
  } catch {
    throw new ConfigError(`no access token at ${paths.tokenFile}`, "Run msoutlook-mcp setup first.");
  }
  if (!text) throw new ConfigError(`access token at ${paths.tokenFile} is empty`, "Run msoutlook-mcp setup --force.");
  return text;
}

export function tokenExists(paths: AppPaths): boolean {
  try {
    return readFileSync(paths.tokenFile, "utf8").trim().length > 0;
  } catch {
    return false;
  }
}

export function purgeConfigAndState(paths: AppPaths): void {
  rmSync(paths.configFile, { force: true });
  rmSync(paths.tokenFile, { force: true });
  rmSync(paths.stateFile, { force: true });
  rmSync(paths.eventsFile, { force: true });
}
