import { homedir } from 'node:os';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { getConfigDir } from '../constants.js';
import { appPaths } from './paths.js';

describe('appPaths and getConfigDir', () => {
  it('uses XDG_STATE_HOME on Linux and macOS and defaults to ~/.local/state/msoutlook-mcp', () => {
    const customXdg = appPaths({ XDG_STATE_HOME: '/tmp/xdg-state' }, 'linux');
    expect(customXdg.stateDir).toBe(join('/tmp/xdg-state', 'msoutlook-mcp'));
    expect(getConfigDir({ XDG_STATE_HOME: '/tmp/xdg-state' }, 'linux')).toBe(
      join('/tmp/xdg-state', 'msoutlook-mcp'),
    );

    const defaultMac = appPaths({}, 'darwin');
    expect(defaultMac.stateDir).toBe(join(homedir(), '.local', 'state', 'msoutlook-mcp'));
    expect(getConfigDir({}, 'darwin')).toBe(join(homedir(), '.local', 'state', 'msoutlook-mcp'));
  });

  it('uses LOCALAPPDATA on win32', () => {
    const winEnv = { LOCALAPPDATA: 'C:\\Users\\alice\\AppData\\Local' };
    const winPaths = appPaths(winEnv, 'win32');
    expect(winPaths.stateDir).toBe(join('C:\\Users\\alice\\AppData\\Local', 'msoutlook-mcp'));
    expect(getConfigDir(winEnv, 'win32')).toBe(
      join('C:\\Users\\alice\\AppData\\Local', 'msoutlook-mcp'),
    );
  });

  it('prefers MSOUTLOOK_MCP_HOME over XDG_STATE_HOME and LOCALAPPDATA', () => {
    const home = '/tmp/custom-msoutlook-home';
    const linuxPaths = appPaths({ MSOUTLOOK_MCP_HOME: home, XDG_STATE_HOME: '/tmp/xdg-state' }, 'linux');
    expect(linuxPaths.stateDir).toBe(home);
    expect(getConfigDir({ MSOUTLOOK_MCP_HOME: home, XDG_STATE_HOME: '/tmp/xdg-state' }, 'linux')).toBe(home);

    const winPaths = appPaths(
      { MSOUTLOOK_MCP_HOME: home, LOCALAPPDATA: 'C:\\Users\\alice\\AppData\\Local' },
      'win32',
    );
    expect(winPaths.stateDir).toBe(home);
    expect(
      getConfigDir({ MSOUTLOOK_MCP_HOME: home, LOCALAPPDATA: 'C:\\Users\\alice\\AppData\\Local' }, 'win32'),
    ).toBe(home);
  });
});
