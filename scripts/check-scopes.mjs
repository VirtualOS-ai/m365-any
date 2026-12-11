// Checks every scope this server can ask for against Microsoft's own definitions: each must be one a person can
// approve without an administrator ("User"), and must exist. Needs the Azure CLI signed in to any tenant.
//   node scripts/check-scopes.mjs [--config-dir ~/.azure]
import { execSync } from 'node:child_process';
import { GROUPS } from '../dist/scopes.js';

const i = process.argv.indexOf('--config-dir');
const env = { ...process.env, ...(i > 0 ? { AZURE_CONFIG_DIR: process.argv[i + 1] } : {}) };
const APPS = { graph: '00000003-0000-0000-c000-000000000000', devops: '499b84ac-1321-427f-aa17-267ca6975798' };

const types = {};
for (const [resource, appId] of Object.entries(APPS)) {
  const out = execSync(`az ad sp show --id ${appId} --query "oauth2PermissionScopes[].[value,type]" -o json`, { env, encoding: 'utf8' });
  types[resource] = Object.fromEntries(JSON.parse(out));
}

let bad = 0;
for (const [group, g] of Object.entries(GROUPS)) {
  for (const s of g.scopes) {
    const t = types[g.resource][s];
    const verdict = t === 'User' ? 'user-consent' : t === undefined ? 'NOT FOUND' : `NEEDS ${t.toUpperCase()}`;
    if (t !== 'User') bad++;
    console.log(`${t === 'User' ? 'ok ' : 'BAD'}  ${group.padEnd(17)} ${g.resource.padEnd(7)} ${s.padEnd(24)} ${verdict}`);
  }
}
console.log(bad ? `\n${bad} scope(s) need attention.` : '\nAll scopes are user-consent.');
process.exit(bad ? 1 : 0);
