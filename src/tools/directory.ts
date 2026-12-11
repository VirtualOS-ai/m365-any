import { z } from 'zod';
import { defineTool, ToolDef, authFor } from '../tool.js';
import { graph } from '../http.js';

// User.ReadBasic.All returns only a person's basic card, so only those fields are asked for.
const BASIC = 'id,displayName,givenName,surname,mail,userPrincipalName';
const quote = (s: string) => s.replace(/"/g, ' ');

export const tools: ToolDef[] = [
  defineTool({
    name: 'me',
    description: 'Who you are signed in as: your name, email and job title.',
    group: 'base',
    shape: {},
    handler: async (_a, ctx) =>
      graph(authFor(ctx, 'base'), 'GET', '/me', { query: { $select: 'id,displayName,mail,userPrincipalName,jobTitle,officeLocation' } }),
  }),
  defineTool({
    name: 'users_search',
    description: 'Find people in the directory by name or email. Returns each person\'s basic card (name, email, id).',
    group: 'directory',
    shape: {
      query: z.string().min(1).describe('Part of a name or email address.'),
      top: z.number().int().min(1).max(25).default(10).describe('How many to return.'),
    },
    handler: async (a, ctx) => {
      const q = quote(a.query);
      const r = await graph(authFor(ctx, 'directory'), 'GET', '/users', {
        query: { $search: `"displayName:${q}" OR "mail:${q}" OR "userPrincipalName:${q}"`, $select: BASIC, $top: a.top },
        headers: { ConsistencyLevel: 'eventual' },
      });
      return r.value;
    },
  }),
  defineTool({
    name: 'user_get',
    description: 'Get one person\'s basic card by email address (user principal name) or id.',
    group: 'directory',
    shape: { user: z.string().min(1).describe('Their email address or id.') },
    handler: async (a, ctx) =>
      graph(authFor(ctx, 'directory'), 'GET', `/users/${encodeURIComponent(a.user)}`, { query: { $select: BASIC } }),
  }),
  defineTool({
    name: 'people_search',
    description: 'Find the people you work with most (ranked by how often you deal with them), by name.',
    group: 'directory',
    shape: {
      query: z.string().min(1).describe('Part of a name.'),
      top: z.number().int().min(1).max(25).default(10),
    },
    handler: async (a, ctx) => {
      const r = await graph(authFor(ctx, 'directory'), 'GET', '/me/people', {
        query: { $search: `"${quote(a.query)}"`, $top: a.top, $select: 'id,displayName,scoredEmailAddresses,userPrincipalName,jobTitle,department,companyName' },
      });
      return r.value;
    },
  }),
];
