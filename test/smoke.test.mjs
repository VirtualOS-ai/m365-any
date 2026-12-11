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
  for (const g of ['base', 'mail_send', 'calendar_read', 'calendar_write', 'todo', 'files_read', 'teams_read', 'chat_write', 'sharepoint_read', 'sharepoint_manage', 'devops_read']) {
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

test('calendar: new events preview with their invitations; all-day events end the day after their last day; mistakes are refused', async () => {
  const client = await connect();
  const call = (name, args) => client.callTool({ name, arguments: args });
  const meeting = await call('calendar_create_event', {
    subject: 'Plan',
    start: '2026-12-14T10:00:00',
    end: '2026-12-14T10:30:00',
    timezone: 'Eastern Standard Time',
    attendees: ['someone@example.com'],
    online_meeting: true,
  });
  const allDay = await call('calendar_create_event', { subject: 'Offsite', start: '2026-12-30', end: '2026-12-31', all_day: true });
  const noEnd = await call('calendar_create_event', { subject: 'x', start: '2026-12-14T10:00:00' });
  const backwards = await call('calendar_create_event', { subject: 'x', start: '2026-12-14', end: '2026-12-13', all_day: true });
  const respond = await call('calendar_respond', { event_id: 'AAMkAD=', response: 'decline', comment: 'Away that week' });
  const nothing = await call('calendar_update_event', { event_id: 'AAMkAD=' });
  const update = await call('calendar_update_event', {
    event_id: 'AAMkAD=',
    start: '2026-12-15T09:00:00',
    end: '2026-12-15T09:30:00',
    remove_attendees: ['someone@example.com'],
    add_optional_attendees: ['other@example.com'],
  });
  await client.close();

  const m = JSON.parse(text(meeting));
  assert.equal(m.dry_run, true);
  assert.deepEqual(m.would.event.start, { dateTime: '2026-12-14T10:00:00', timeZone: 'Eastern Standard Time' });
  assert.deepEqual(m.would.event.attendees, [{ emailAddress: { address: 'someone@example.com' }, type: 'required' }]);
  assert.equal(m.would.event.isOnlineMeeting, true);
  assert.equal(m.would.event.onlineMeetingProvider, 'teamsForBusiness');
  assert.deepEqual(m.would.invitations_go_to, ['someone@example.com']);

  const d = JSON.parse(text(allDay)).would.event;
  assert.equal(d.isAllDay, true);
  assert.equal(d.start.dateTime, '2026-12-30T00:00:00');
  assert.equal(d.end.dateTime, '2027-01-01T00:00:00');
  assert.equal(JSON.parse(text(allDay)).would.invitations_go_to, 'nobody: there are no attendees');

  assert.equal(noEnd.isError, true);
  assert.match(text(noEnd), /start and end/);
  assert.equal(backwards.isError, true);
  assert.match(text(backwards), /before start/);

  const r = JSON.parse(text(respond)).would;
  assert.equal(r.response, 'decline');
  assert.equal(r.organizer_is_told, true);

  assert.equal(nothing.isError, true);
  assert.match(text(nothing), /Nothing to change/);

  const u = JSON.parse(text(update)).would;
  assert.equal(u.changes.start.dateTime, '2026-12-15T09:00:00');
  assert.equal(u.changes.subject, undefined);
  assert.deepEqual(u.remove_attendees, ['someone@example.com']);
  assert.deepEqual(u.add_attendees, ['other@example.com (optional)']);
});

test('sharepoint: a new list previews its columns as Graph wants them; column mistakes are refused', async () => {
  const client = await connect();
  const call = (name, args) => client.callTool({ name, arguments: args });
  const site = 'contoso.sharepoint.com,1a2b,3c4d';
  const created = await call('list_create', {
    site_id: site,
    display_name: 'Books',
    columns: [
      { name: 'Author', type: 'text' },
      { name: 'Status', type: 'choice', choices: ['Draft', 'Done'] },
      { name: 'Due', type: 'date', required: true },
      { name: 'Pages', type: 'number', decimals: 0, min: 1 },
      { name: 'Owner', type: 'person', multiple: true },
      { name: 'Code', type: 'text', display_name: 'Book code', enforce_unique: true },
      { name: 'Price', type: 'currency' },
    ],
  });
  const noChoices = await call('list_column_create', { site_id: site, list_id: 'L1', name: 'Status', type: 'choice' });
  const wrongOption = await call('list_column_create', { site_id: site, list_id: 'L1', name: 'Notes', type: 'note', max_length: 10 });
  const badName = await call('list_column_create', { site_id: site, list_id: 'L1', name: 'Due date', type: 'date' });
  const title = await call('list_create', { site_id: site, display_name: 'X', columns: [{ name: 'Title', type: 'text' }] });
  const twice = await call('list_create', { site_id: site, display_name: 'X', columns: [{ name: 'A', type: 'text' }, { name: 'a', type: 'note' }] });
  const colUpdate = await call('list_column_update', { site_id: site, list_id: 'L1', column_id: 'C1', display_name: 'Book status', choices: ['Draft', 'Review', 'Done'] });
  const colNothing = await call('list_column_update', { site_id: site, list_id: 'L1', column_id: 'C1' });
  await client.close();

  const list = JSON.parse(text(created)).would.list;
  assert.equal(list.displayName, 'Books');
  assert.equal(list.list.template, 'genericList');
  const col = Object.fromEntries(list.columns.map((c) => [c.name, c]));
  assert.deepEqual(col.Author.text, { allowMultipleLines: false, maxLength: 255 });
  assert.deepEqual(col.Status.choice, { choices: ['Draft', 'Done'], allowTextEntry: false, displayAs: 'dropDownMenu' });
  assert.equal(col.Due.dateTime.format, 'dateOnly');
  assert.equal(col.Due.required, true);
  assert.deepEqual(col.Pages.number, { minimum: 1, decimalPlaces: 'none' });
  assert.deepEqual(col.Owner.personOrGroup, { chooseFromType: 'peopleOnly', allowMultipleSelection: true });
  assert.equal(col.Code.displayName, 'Book code');
  assert.equal(col.Code.enforceUniqueValues, true);
  assert.equal(col.Code.indexed, true);
  assert.deepEqual(col.Price.currency, { locale: 'en-us' });

  assert.equal(noChoices.isError, true);
  assert.match(text(noChoices), /needs choices/);
  assert.equal(wrongOption.isError, true);
  assert.match(text(wrongOption), /max_length only applies to text/);
  assert.equal(badName.isError, true);
  assert.equal(title.isError, true);
  assert.match(text(title), /Title column/);
  assert.equal(twice.isError, true);
  assert.match(text(twice), /Two columns/);

  const cu = JSON.parse(text(colUpdate)).would;
  assert.equal(cu.changes.displayName, 'Book status');
  assert.deepEqual(cu.choices, ['Draft', 'Review', 'Done']);
  assert.equal(colNothing.isError, true);
  assert.match(text(colNothing), /Nothing to change/);
});

test('personal accounts: groups say whether personal accounts can use them; work-only tools are marked; a personal sign-in refuses work-only groups', async () => {
  const client = await connect();
  const groups = JSON.parse(text(await client.callTool({ name: 'auth_groups', arguments: {} })));
  const { tools } = await client.listTools();
  const refused = await client.callTool({ name: 'auth_sign_in', arguments: { personal: true, groups: ['base', 'teams_read', 'sharepoint_read'] } });
  await client.close();

  const personal = Object.fromEntries(groups.map((g) => [g.group, g.personal_accounts]));
  for (const g of ['base', 'mail_read', 'mail_send', 'calendar_read', 'calendar_write', 'todo', 'files_read']) assert.equal(personal[g], true, g);
  for (const g of ['directory', 'teams_read', 'chat_write', 'channel_post', 'sharepoint_read', 'sharepoint_write', 'sharepoint_manage', 'devops_read', 'devops_write']) {
    assert.equal(personal[g], false, g);
  }

  const desc = Object.fromEntries(tools.map((t) => [t.name, t.description]));
  const WORK_ONLY = /\[Work or school accounts only\.\]/;
  for (const n of ['calendar_free_busy', 'planner_my_tasks', 'planner_create_task', 'chats_list', 'list_items', 'drive_children', 'users_search', 'devops_repos']) {
    assert.match(desc[n], WORK_ONLY, n);
  }
  for (const n of ['me', 'mail_list', 'mail_send', 'calendar_list_events', 'calendar_create_event', 'calendar_respond', 'todo_list_lists', 'todo_create_task', 'onedrive_children', 'onedrive_read_text', 'onedrive_download']) {
    assert.doesNotMatch(desc[n], WORK_ONLY, n);
  }

  assert.equal(refused.isError, true);
  assert.match(text(refused), /Personal Microsoft accounts can't use teams_read, sharepoint_read/);
  assert.match(text(refused), /files_read/);
});

test('personal accounts are told apart by their tenant', async () => {
  const { isPersonalAccount, PERSONAL_TENANT } = await import('../dist/auth.js');
  assert.equal(isPersonalAccount({ tenantId: PERSONAL_TENANT }), true);
  assert.equal(isPersonalAccount({ tenantId: PERSONAL_TENANT.toUpperCase() }), true);
  assert.equal(isPersonalAccount({ tenantId: '9ef609f3-670b-4d67-88df-7f46ddc39b09' }), false);
});