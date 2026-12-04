#!/usr/bin/env node
/**
 * Standalone CLI for Microsoft Outlook.
 */

import { createTools } from './tools/index.js';
import { Guardrails } from './config/guardrails.js';
import { appPaths } from './config/paths.js';
import { runSetup } from './setup.js';

function parseArgs(args: string[]): { command?: string; params: Record<string, unknown> } {
  if (args.length === 0) return { params: {} };
  const command = args[0];
  const params: Record<string, unknown> = {};

  for (let i = 1; i < args.length; i++) {
    const arg = args[i];
    if (arg.startsWith('--')) {
      const key = arg.slice(2);
      const next = args[i + 1];
      if (next && !next.startsWith('--')) {
        params[key] = next === 'true' ? true : next === 'false' ? false : !isNaN(Number(next)) ? Number(next) : next;
        i++;
      } else {
        params[key] = true;
      }
    } else if (i === 1) {
      params['query'] = arg;
      params['entry_id'] = arg;
    }
  }

  return { command, params };
}

async function main() {
  const argv = process.argv.slice(2);
  const { command, params } = parseArgs(argv);

  const paths = appPaths();
  const guardrails = Guardrails.fromPaths(paths);
  const toolContext = {
    guardrails,
    paths,
    version: '0.3.1',
    now: () => new Date(),
  };

  const registry = createTools(toolContext);

  if (!command || command === 'help' || command === '--help' || command === '-h') {
    console.log('msoutlook CLI - Microsoft Outlook MCP & Tool Interface\n');
    console.log('Available Commands / Tools:');
    console.log(`  ${'setup'.padEnd(24)} Ensure config exists, sign in if needed, and print MCP client config`);
    for (const t of registry.list()) {
      console.log(`  ${t.name.padEnd(24)} ${t.description.split('.')[0]}`);
    }
    console.log('\nUsage: msoutlook <command> [--key value]');
    return;
  }

  if (command === 'setup') {
    await runSetup({ force: Boolean(params.force), paths, registry });
    return;
  }

  const toolName = registry.has(command) ? command : `outlook_${command}`;
  if (!registry.has(toolName)) {
    console.error(`Unknown command: "${command}". Run "msoutlook" to list available commands.`);
    process.exit(1);
  }

  const result = await registry.call(toolName, params);
  if (result.isError) {
    console.error(JSON.stringify(result.data, null, 2));
    process.exit(1);
  } else {
    console.log(JSON.stringify(result.data, null, 2));
  }
}

main().catch(err => {
  console.error(err);
  process.exit(1);
});
