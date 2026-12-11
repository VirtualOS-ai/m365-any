#!/usr/bin/env node
import { readFileSync } from 'node:fs';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { registerAll } from './tool.js';
import { ALL_TOOLS } from './registry.js';

// The version comes from package.json (one level up from dist/ and src/), so it can't drift from the release.
const { version } = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8')) as { version: string };

const server = new McpServer(
  { name: 'm365-any', version },
  {
    instructions:
      'Microsoft 365 and Azure DevOps Git, as the signed-in person, in any tenant. Start with auth_groups and auth_sign_in. ' +
      'Tools that change something preview first: show the person the preview and call again with confirm: true only when they agree.',
  },
);
registerAll(server, ALL_TOOLS);
await server.connect(new StdioServerTransport());
