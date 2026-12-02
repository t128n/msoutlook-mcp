#!/usr/bin/env node
/**
 * Entry point for msoutlook-mcp server.
 */

import { OutlookServer } from './server.js';
import * as log from './utils/logger.js';

async function main() {
  try {
    const server = new OutlookServer();
    await server.start();
  } catch (error) {
    log.error('main', `Failed to start Outlook MCP server: ${error instanceof Error ? error.message : String(error)}`);
    process.exit(1);
  }
}

main();
