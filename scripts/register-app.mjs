// Registers (or updates) the Entra app this server signs in with: one public client that any work or school tenant, and
// any personal Microsoft account, can sign in to, each with its own consent. By default this only PRINTS what it would do; add --apply to do it.
//   node scripts/register-app.mjs [--apply] [--name "M365 Any MCP"] [--config-dir ~/.azure-vOS]
// The signed-in Azure CLI account's tenant becomes the app's home tenant.
import { execSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { GROUPS } from '../dist/scopes.js';

const arg = (flag, fallback) => {
  const i = process.argv.indexOf(flag);
  return i > 0 ? process.argv[i + 1] : fallback;
};
const apply = process.argv.includes('--apply');
const name = arg('--name', 'M365 Any MCP');
const env = { ...process.env, ...(arg('--config-dir') ? { AZURE_CONFIG_DIR: arg('--config-dir') } : {}) };
const run = (cmd) => execSync(cmd, { env, encoding: 'utf8' }).trim();
const APPS = { graph: '00000003-0000-0000-c000-000000000000', devops: '499b84ac-1321-427f-aa17-267ca6975798' };

const account = JSON.parse(run('az account show -o json'));
console.log(`Signed in to the Azure CLI as ${account.user.name}, tenant ${account.tenantId}.`);

// Scope names -> the ids Entra wants in requiredResourceAccess.
const required = [];
for (const [resource, appId] of Object.entries(APPS)) {
  const ids = Object.fromEntries(JSON.parse(run(`az ad sp show --id ${appId} --query "oauth2PermissionScopes[].[value,id]" -o json`)));
  const wanted = [...new Set(Object.values(GROUPS).filter((g) => g.resource === resource).flatMap((g) => g.scopes))];
  const missing = wanted.filter((s) => !ids[s]);
  if (missing.length) throw new Error(`${resource}: no such scope in this tenant: ${missing.join(', ')}`);
  required.push({ resourceAppId: appId, resourceAccess: wanted.map((s) => ({ id: ids[s], type: 'Scope' })) });
  console.log(`  ${resource}: ${wanted.length} delegated permissions: ${wanted.join(', ')}`);
}

const existing = JSON.parse(run(`az ad app list --display-name "${name}" --query "[].{appId:appId,audience:signInAudience}" -o json`));
console.log(existing.length ? `An app named "${name}" exists (${existing[0].appId}, ${existing[0].audience}): it would be updated.` : `No app named "${name}": it would be created.`);
console.log('Settings: sign-in audience AzureADandPersonalMicrosoftAccount (any work or school tenant, and personal Microsoft accounts); v2 access tokens; public client; redirect http://localhost.');

if (!apply) {
  console.log('\nNothing was changed. Run again with --apply to do it.');
  process.exit(0);
}

const file = path.join(os.tmpdir(), `m365-any-required-${process.pid}.json`);
fs.writeFileSync(file, JSON.stringify(required));
try {
  let appId;
  if (existing.length) {
    appId = existing[0].appId;
    run(`az ad app update --id ${appId} --public-client-redirect-uris http://localhost --is-fallback-public-client true --required-resource-accesses @"${file}"`);
  } else {
    appId = run(
      `az ad app create --display-name "${name}" --sign-in-audience AzureADMultipleOrgs --public-client-redirect-uris http://localhost --is-fallback-public-client true --required-resource-accesses @"${file}" --query appId -o tsv`,
    );
  }
  // Personal Microsoft accounts need v2 access tokens; set that together with the audience in one change.
  const patch = path.join(os.tmpdir(), `m365-any-audience-${process.pid}.json`);
  fs.writeFileSync(patch, JSON.stringify({ api: { requestedAccessTokenVersion: 2 }, signInAudience: 'AzureADandPersonalMicrosoftAccount' }));
  try {
    run(`az rest --method PATCH --uri "https://graph.microsoft.com/v1.0/applications(appId='${appId}')" --headers "Content-Type=application/json" --body @"${patch}"`);
  } finally {
    fs.rmSync(patch, { force: true });
  }
  console.log(`\nDone. Client id: ${appId}\nSet it for the server:  M365_CLIENT_ID=${appId}`);
  console.log(`If a tenant blocks user consent, its administrator can approve it once at:\n  https://login.microsoftonline.com/<tenant>/adminconsent?client_id=${appId}`);
} finally {
  fs.rmSync(file, { force: true });
}
