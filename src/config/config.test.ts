import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ConfigError, DEFAULT_CONFIG, loadConfig, validateConfig } from "./config.js";
import { appPaths } from "./paths.js";

describe("config", () => {
  const tempDirs: string[] = [];

  function makeTempPaths() {
    const dir = mkdtempSync(join(tmpdir(), "msoutlook-config-test-"));
    tempDirs.push(dir);
    return appPaths({ MSOUTLOOK_MCP_HOME: dir });
  }

  afterEach(() => {
    for (const dir of tempDirs.splice(0)) {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it("auto-creates config.json with defaults when missing on loadConfig()", () => {
    const paths = makeTempPaths();
    const loaded = loadConfig(paths);

    expect(loaded).toEqual({ version: 1, allow_send: false });
    expect(loaded).toEqual(DEFAULT_CONFIG);

    const onDisk = JSON.parse(readFileSync(paths.configFile, "utf8"));
    expect(onDisk).toEqual({ version: 1, allow_send: false });
  });

  it("silently ignores unknown and legacy keys in validateConfig()", () => {
    const legacy = {
      version: 1,
      allow_send: true,
      port: 28471,
      allowed_recipients: ["@example.com"],
      shared_mailboxes: ["shared@example.com"],
      auto_launch_outlook: false,
      start_outlook_at_logon: true,
      poll_interval_ms: 30000,
      event_folders: ["inbox"],
      log_level: "info",
      extra_unknown_key: "ignored",
    };

    const validated = validateConfig(legacy);
    expect(validated).toEqual({ version: 1, allow_send: true });
  });

  it("rejects unsupported config version or non-boolean allow_send", () => {
    expect(() => validateConfig({ version: 2, allow_send: false })).toThrow(ConfigError);
    expect(() => validateConfig({ version: 1, allow_send: "yes" })).toThrow(ConfigError);
    expect(() => validateConfig("not-an-object")).toThrow(ConfigError);
  });

  it("loads an existing config.json with legacy keys cleanly", () => {
    const paths = makeTempPaths();
    writeFileSync(
      paths.configFile,
      JSON.stringify({ version: 1, allow_send: true, port: 1234, allowed_recipients: ["a@b.com"] }),
      "utf8",
    );

    expect(loadConfig(paths)).toEqual({ version: 1, allow_send: true });
  });
});
