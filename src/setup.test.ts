import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { appPaths } from './config/paths.js';
import { runSetup } from './setup.js';

describe('runSetup', () => {
  const tempDirs: string[] = [];

  function makeTempPaths() {
    const dir = mkdtempSync(join(tmpdir(), 'msoutlook-setup-test-'));
    tempDirs.push(dir);
    return appPaths({ MSOUTLOOK_MCP_HOME: dir });
  }

  afterEach(() => {
    for (const dir of tempDirs.splice(0)) {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it('auto-creates config.json, skips login when already authenticated, and prints MCP snippet', async () => {
    const paths = makeTempPaths();
    const call = vi.fn(async (name: string) => {
      if (name === 'outlook_status') {
        return { data: { status: 'AUTHENTICATED' } };
      }
      throw new Error(`unexpected tool call: ${name}`);
    });
    const output: string[] = [];

    await runSetup({
      paths,
      registry: { call },
      log: (msg) => output.push(msg),
    });

    const configOnDisk = JSON.parse(readFileSync(paths.configFile, 'utf8'));
    expect(configOnDisk).toEqual({ version: 1, allow_send: false });

    expect(call).toHaveBeenCalledTimes(1);
    expect(call).toHaveBeenCalledWith('outlook_status', {});

    const printed = output.join('\n');
    expect(printed).toContain('npx');
    expect(printed).toContain('msoutlook-mcp@latest');
    expect(printed).toContain(paths.configFile);
    expect(printed).toContain('allow_send');
  });

  it('runs outlook_login when not authenticated', async () => {
    const paths = makeTempPaths();
    const call = vi.fn(async (name: string) => {
      if (name === 'outlook_status') {
        return { data: { status: 'NOT_AUTHENTICATED' } };
      }
      if (name === 'outlook_login') {
        return { data: { status: 'SUCCESS' } };
      }
      throw new Error(`unexpected tool call: ${name}`);
    });

    await runSetup({
      paths,
      registry: { call },
      log: () => {},
    });

    expect(call).toHaveBeenNthCalledWith(1, 'outlook_status', {});
    expect(call).toHaveBeenNthCalledWith(2, 'outlook_login', { force: false });
  });

  it('runs outlook_login with force=true even if status would be authenticated', async () => {
    const paths = makeTempPaths();
    const call = vi.fn(async (name: string) => {
      if (name === 'outlook_login') {
        return { data: { status: 'SUCCESS' } };
      }
      throw new Error(`unexpected tool call: ${name}`);
    });

    await runSetup({
      force: true,
      paths,
      registry: { call },
      log: () => {},
    });

    expect(call).toHaveBeenCalledTimes(1);
    expect(call).toHaveBeenCalledWith('outlook_login', { force: true });
  });

  it('throws when outlook_login fails', async () => {
    const paths = makeTempPaths();
    const call = vi.fn(async (name: string) => {
      if (name === 'outlook_status') {
        return { data: { status: 'NOT_AUTHENTICATED' } };
      }
      return {
        isError: true,
        data: { error: 'LOGIN_FAILED', message: 'Browser closed by user' },
      };
    });

    await expect(
      runSetup({
        paths,
        registry: { call },
        log: () => {},
      }),
    ).rejects.toThrow('Browser closed by user');
  });
});
