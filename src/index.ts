#!/usr/bin/env node
/**
 * Entry point for msoutlook-mcp server.
 */

import { OutlookServer } from './server.js';
import { runSetup } from './setup.js';
import * as log from './utils/logger.js';

async function main() {
  try {
    if (process.argv[2] === 'setup') {
      const force = process.argv.slice(3).includes('--force');
      await runSetup({ force });
      return;
    }
    const server = new OutlookServer();
    await server.start();
  } catch (error) {
    log.error('main', `Failed to start Outlook MCP server: ${error instanceof Error ? error.message : String(error)}`);
    process.exit(1);
  }
}

main();
