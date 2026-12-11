#!/usr/bin/env node
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { registerAll } from './tool.js';
import { ALL_TOOLS } from './registry.js';

const server = new McpServer(
  { name: 'm365-any', version: '0.1.0' },
  {
    instructions:
      'Microsoft 365 and Azure DevOps Git, as the signed-in person, in any tenant. Start with auth_groups and auth_sign_in. ' +
      'Tools that change something preview first: show the person the preview and call again with confirm: true only when they agree.',
  },
);
registerAll(server, ALL_TOOLS);
await server.connect(new StdioServerTransport());
