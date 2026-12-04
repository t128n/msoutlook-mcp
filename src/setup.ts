/**
 * Interactive one-command setup for msoutlook-mcp.
 */

import { loadConfig } from './config/config.js';
import { Guardrails } from './config/guardrails.js';
import { appPaths, type AppPaths } from './config/paths.js';
import { createTools, type ToolRegistry } from './tools/index.js';

export interface SetupOptions {
  force?: boolean;
  paths?: AppPaths;
  registry?: Pick<ToolRegistry, 'call'>;
  log?: (message: string) => void;
}

export const MCP_CLIENT_CONFIG_SNIPPET = {
  mcpServers: {
    msoutlook: {
      command: 'npx',
      args: ['-y', 'msoutlook-mcp@latest'],
    },
  },
};

export async function runSetup(options: SetupOptions = {}): Promise<void> {
  const paths = options.paths ?? appPaths();
  const log = options.log ?? ((msg: string) => console.log(msg));
  const force = Boolean(options.force);

  // 1. Ensure config.json exists (auto-creates with defaults if missing)
  loadConfig(paths);

  // 2. Check session status; run browser login if not signed in or --force
  const registry =
    options.registry ??
    createTools({
      guardrails: Guardrails.fromPaths(paths),
      paths,
      version: '0.3.1',
      now: () => new Date(),
    });

  let needsLogin = force;
  if (!needsLogin) {
    const statusRes = await registry.call('outlook_status', {});
    const status = (statusRes.data as { status?: string } | undefined)?.status;
    needsLogin = status !== 'AUTHENTICATED';
  }

  if (needsLogin) {
    const loginRes = await registry.call('outlook_login', { force });
    if (loginRes.isError) {
      const errData = loginRes.data as { message?: string; error?: string } | undefined;
      throw new Error(errData?.message || errData?.error || 'Outlook login failed');
    }
  }

  // 3. Print copy-paste MCP client JSON snippet, config.json path, and allow_send note
  log('Setup complete!\n');
  log('Add this to your MCP client configuration (e.g. Claude Desktop, Cursor, Windsurf):');
  log(JSON.stringify(MCP_CLIENT_CONFIG_SNIPPET, null, 2));
  log(`\nConfig file: ${paths.configFile}`);
  log('Note: allow_send is false by default. Edit config.json and set "allow_send": true to enable sending.');
}
