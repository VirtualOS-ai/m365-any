import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import os from 'node:os';
import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

async function connect(env = {}) {
  const home = fs.mkdtempSync(path.join(os.tmpdir(), 'm365-any-test-'));
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [path.join(root, 'dist', 'index.js')],
    env: { ...process.env, M365_ANY_HOME: home, M365_CLIENT_ID: '', AZURE_DEVOPS_ORG: '', ...env },
    stderr: 'pipe',
  });
  const client = new Client({ name: 'test', version: '0.0.0' });
  await client.connect(transport);
  return client;
}
const text = (r) => r.content.map((c) => c.text).join('');

test('lists every tool, each named once, each saying which permission group it needs', async () => {
  const client = await connect();
  const { tools } = await client.listTools();
  await client.close();
  assert.ok(tools.length >= 45, `only ${tools.length} tools`);
  assert.equal(new Set(tools.map((t) => t.name)).size, tools.length);
  for (const t of tools) {
    assert.match(t.name, /^[a-z][a-z0-9_]*$/);
    if (!t.name.startsWith('auth_')) assert.match(t.description, /\[Needs: [a-z_]+: /, `${t.name} names no group`);
  }
});

test('every tool that changes something takes confirm and is marked as changing; the rest are read-only', async () => {
  const client = await connect();
  const { tools } = await client.listTools();
  await client.close();
  for (const t of tools) {
    const changes = /Changes something/.test(t.description);
    assert.equal(t.annotations?.readOnlyHint, !changes, `${t.name} read-only flag`);
    assert.equal(Boolean(t.inputSchema.properties?.confirm), changes, `${t.name} confirm argument`);
  }
});

test('a change without confirm is only previewed, and needs no sign-in to preview', async () => {
  const client = await connect();
  const r = await client.callTool({
    name: 'mail_send',
    arguments: { to: ['someone@example.com'], subject: 'Hello', body: 'Hi' },
  });
  await client.close();
  assert.ok(!r.isError);
  const j = JSON.parse(text(r));
  assert.equal(j.dry_run, true);
  assert.deepEqual(j.would.to, ['someone@example.com']);
  assert.match(j.message, /confirm: true/);
});

test('with no client id set, a read says how to fix that', async () => {
  const client = await connect();
  const r = await client.callTool({ name: 'me', arguments: {} });
  await client.close();
  assert.equal(r.isError, true);
  assert.match(text(r), /M365_CLIENT_ID/);
});

test('with a client id but nobody signed in, a read says to call auth_sign_in', async () => {
  const client = await connect({ M365_CLIENT_ID: '00000000-0000-0000-0000-000000000000' });
  const r = await client.callTool({ name: 'mail_list', arguments: {} });
  const accounts = await client.callTool({ name: 'auth_list_accounts', arguments: {} });
  await client.close();
  assert.equal(r.isError, true);
  assert.match(text(r), /auth_sign_in/);
  assert.deepEqual(JSON.parse(text(accounts)).accounts, []);
});

test('auth_groups lists every group', async () => {
  const client = await connect();
  const r = await client.callTool({ name: 'auth_groups', arguments: {} });
  await client.close();
  const names = JSON.parse(text(r)).map((g) => g.group);
  for (const g of ['base', 'mail_send', 'calendar_read', 'todo', 'teams_read', 'chat_write', 'sharepoint_read', 'devops_read']) {
    assert.ok(names.includes(g), g);
  }
});

test('every tool names a group that exists, and Graph and DevOps groups cannot be mixed in one sign-in', async () => {
  const { ALL_TOOLS } = await import('../dist/registry.js');
  const { GROUPS, qualifiedScopes } = await import('../dist/scopes.js');
  for (const t of ALL_TOOLS) if (t.group) assert.ok(GROUPS[t.group], `${t.name} -> ${t.group}`);
  assert.throws(() => qualifiedScopes(['base', 'devops_read']), /separate/);
  assert.deepEqual(qualifiedScopes(['mail_read']), ['https://graph.microsoft.com/Mail.Read']);
  assert.deepEqual(qualifiedScopes(['devops_read']), [
    '499b84ac-1321-427f-aa17-267ca6975798/vso.code',
    '499b84ac-1321-427f-aa17-267ca6975798/vso.project',
  ]);
});

test('request helpers: query strings keep $ keys and drop empty values; site ids are checked', async () => {
  const { qs } = await import('../dist/http.js');
  const { siteId } = await import('../dist/tools/sharepoint.js');
  assert.equal(qs({ $top: 5, $filter: "status ne 'completed'", skip: undefined, empty: '' }), "$top=5&$filter=status%20ne%20'completed'");
  assert.equal(siteId('contoso.sharepoint.com,1a2b,3c4d'), 'contoso.sharepoint.com,1a2b,3c4d');
  assert.throws(() => siteId('../v1.0/me'), /not a site id/);
});

test('the Azure DevOps organization follows the account: named, then exact account, tenant, domain, then the default', async () => {
  const { pickOrg, parseOrgMap } = await import('../dist/org.js');
  const map = parseOrgMap('{"@virtualos.ai":"virutalos","@intelligentagency.ai":"IntelligentAgencyInc","special@virtualos.ai":"Other","tenant-9":"ByTenant"}');
  assert.equal(pickOrg(map, { username: 'Chris@virtualos.ai', tenantId: 't1' }), 'virutalos');
  assert.equal(pickOrg(map, { username: 'chris@intelligentagency.ai', tenantId: 't2' }), 'IntelligentAgencyInc');
  assert.equal(pickOrg(map, { username: 'Special@virtualos.ai', tenantId: 't1' }), 'Other');
  assert.equal(pickOrg(map, { username: 'someone@elsewhere.com', tenantId: 'TENANT-9' }), 'ByTenant');
  assert.equal(pickOrg(map, { username: 'someone@elsewhere.com', tenantId: 't3' }), undefined);
  assert.equal(pickOrg(map, { username: 'someone@elsewhere.com', tenantId: 't3' }, undefined, 'Default'), 'Default');
  assert.equal(pickOrg(map, { username: 'chris@intelligentagency.ai', tenantId: 't2' }, 'Named'), 'Named');
  assert.deepEqual(parseOrgMap(undefined), {});
  assert.throws(() => parseOrgMap('not json'), /JSON/);
});
