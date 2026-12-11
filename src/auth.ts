import * as msal from '@azure/msal-node';
import fs from 'node:fs';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { CLIENT_ID, DEFAULT_TENANT, LOGIN_HOST, TOKEN_CACHE_FILE } from './config.js';
import { GROUPS, GroupName, PERSONAL_GROUPS, qualifiedScopes } from './scopes.js';

/** Raised when a tool needs a sign-in (or a consent) that hasn't happened yet. The message says exactly what to do. */
export class NeedsSignInError extends Error {}

/** The tenant every personal Microsoft account (Outlook.com, Hotmail, Live) belongs to. */
export const PERSONAL_TENANT = '9188040d-6c67-4c5b-b112-36a304b66dad';
export const isPersonalAccount = (a: { tenantId: string }) => (a.tenantId ?? '').toLowerCase() === PERSONAL_TENANT;
/** Where an account's tokens come from: its own tenant, or "consumers" for a personal account. */
const tenantForAccount = (a: { tenantId: string }) => (isPersonalAccount(a) ? 'consumers' : a.tenantId);

function requireClientId(): string {
  if (!CLIENT_ID) {
    throw new Error(
      "M365_CLIENT_ID isn't set. Register the app once (node scripts/register-app.mjs --apply) and put its client id in this " +
        "server's environment as M365_CLIENT_ID.",
    );
  }
  return CLIENT_ID;
}

// One file holds every signed-in account's tokens, shared by every authority's client below. Nothing is written to stdout:
// stdout is the MCP channel.
const cachePlugin: msal.ICachePlugin = {
  beforeCacheAccess: async (context: msal.TokenCacheContext) => {
    if (fs.existsSync(TOKEN_CACHE_FILE)) {
      try {
        context.tokenCache.deserialize(fs.readFileSync(TOKEN_CACHE_FILE, 'utf-8'));
      } catch {
        // A damaged cache is dropped; the next sign-in rebuilds it.
        fs.rmSync(TOKEN_CACHE_FILE, { force: true });
      }
    }
  },
  afterCacheAccess: async (context: msal.TokenCacheContext) => {
    if (context.cacheHasChanged) {
      fs.mkdirSync(path.dirname(TOKEN_CACHE_FILE), { recursive: true });
      fs.writeFileSync(TOKEN_CACHE_FILE, context.tokenCache.serialize(), { mode: 0o600 });
    }
  },
};

const clients = new Map<string, msal.PublicClientApplication>();

function client(authority: string): msal.PublicClientApplication {
  let c = clients.get(authority);
  if (!c) {
    c = new msal.PublicClientApplication({
      auth: { clientId: requireClientId(), authority },
      cache: { cachePlugin },
      system: { loggerOptions: { loggerCallback: () => {}, piiLoggingEnabled: false, logLevel: msal.LogLevel.Error } },
    });
    clients.set(authority, c);
  }
  return c;
}

const authorityFor = (tenant: string) => `${LOGIN_HOST}/${tenant}`;

export async function listAccounts(): Promise<msal.AccountInfo[]> {
  return client(authorityFor(DEFAULT_TENANT)).getAllAccounts();
}

export function describeAccount(a: msal.AccountInfo) {
  return { username: a.username, name: a.name, kind: isPersonalAccount(a) ? 'personal' : 'work or school', tenant_id: a.tenantId, home_account_id: a.homeAccountId };
}

/** The account a call is for: the one named, or the only one signed in. */
export async function resolveAccount(hint?: string): Promise<msal.AccountInfo> {
  const accounts = await listAccounts();
  if (accounts.length === 0) {
    throw new NeedsSignInError(
      'No account is signed in. Call auth_sign_in (groups: ["base"]), finish the sign-in in the browser window, then try again.',
    );
  }
  if (hint) {
    const h = hint.toLowerCase();
    const found = accounts.find((a) => a.username.toLowerCase() === h || a.homeAccountId === hint);
    if (!found) {
      throw new Error(`No signed-in account matches "${hint}". Signed in: ${accounts.map((a) => a.username).join(', ')}.`);
    }
    return found;
  }
  if (accounts.length === 1) return accounts[0];
  throw new Error(`More than one account is signed in; say which one with the account argument: ${accounts.map((a) => a.username).join(', ')}.`);
}

const NEEDS_INTERACTION = new Set([
  'consent_required',
  'interaction_required',
  'login_required',
  'invalid_grant',
  'no_tokens_found',
  'refresh_token_expired',
  'no_account_error',
]);

/** An access token for the account and the scope group, or a NeedsSignInError saying how to get one. */
export async function getToken(accountHint: string | undefined, group: GroupName): Promise<string> {
  const account = await resolveAccount(accountHint);
  if (isPersonalAccount(account) && !GROUPS[group].personal) {
    throw new Error(`"${group}" works only for work or school accounts, and ${account.username} is a personal Microsoft account.`);
  }
  const authority = authorityFor(tenantForAccount(account));
  try {
    const result = await client(authority).acquireTokenSilent({ scopes: qualifiedScopes([group]), account, authority });
    return result.accessToken;
  } catch (e) {
    const code = (e as { errorCode?: string }).errorCode ?? '';
    if (e instanceof msal.InteractionRequiredAuthError || NEEDS_INTERACTION.has(code)) {
      throw new NeedsSignInError(
        `"${group}" (${GROUPS[group].about}) isn't approved yet for ${account.username}. Call auth_sign_in with ` +
          `groups ["${group}"] and login_hint "${account.username}", approve in the browser window, then try again.`,
      );
    }
    throw e;
  }
}

// ---- signing in ----------------------------------------------------------------------------------------------

async function openBrowser(url: string): Promise<void> {
  const [cmd, args] =
    process.platform === 'win32'
      ? ['rundll32', ['url.dll,FileProtocolHandler', url]]
      : process.platform === 'darwin'
        ? ['open', [url]]
        : ['xdg-open', [url]];
  await new Promise<void>((resolve, reject) => {
    const child = spawn(cmd as string, args as string[], { stdio: 'ignore', detached: true });
    child.once('error', reject);
    child.once('spawn', () => {
      child.unref();
      resolve();
    });
  });
}

const page = (title: string, body: string) =>
  `<!doctype html><meta charset="utf-8"><title>${title}</title><body style="font:16px system-ui;margin:3rem"><h2>${title}</h2><p>${body}</p>`;

const pending = new Map<string, Promise<void>>();
const outcomes = new Map<string, string>();

export interface SignInOptions {
  groups: GroupName[];
  tenant?: string;
  loginHint?: string;
  deviceCode?: boolean;
  /** A personal Microsoft account: signs in at "consumers" and allows only the groups personal accounts can use. */
  personal?: boolean;
}

/**
 * Starts a sign-in and returns at once with what the person must do. The browser (or device-code) step finishes in the
 * background and the token lands in the cache, so a tool call never hangs waiting for a person.
 */
export async function startSignIn(opts: SignInOptions): Promise<string> {
  const groups = opts.groups.length ? opts.groups : (['base'] as GroupName[]);
  if (opts.personal) {
    const workOnly = groups.filter((g) => !GROUPS[g].personal);
    if (workOnly.length) {
      throw new Error(
        `Personal Microsoft accounts can't use ${workOnly.join(', ')}: Microsoft offers those only to work or school accounts. ` +
          `Groups a personal account can use: ${PERSONAL_GROUPS.join(', ')}.`,
      );
    }
  }
  const scopes = qualifiedScopes(groups);
  const authority = authorityFor(opts.tenant ?? (opts.personal ? 'consumers' : DEFAULT_TENANT));
  const key = `${authority}|${scopes.join(' ')}|${opts.loginHint ?? ''}`;
  if (pending.has(key)) return 'A sign-in for these groups is already open. Finish it in the browser window, then try your request again.';
  outcomes.delete(key);

  const c = client(authority);
  if (opts.deviceCode) {
    return new Promise<string>((resolve, reject) => {
      const run = c.acquireTokenByDeviceCode({ scopes, authority, deviceCodeCallback: (r) => resolve(r.message) });
      pending.set(
        key,
        run
          .then((r) => void outcomes.set(key, `signed in as ${r?.account?.username}`))
          .catch((e) => void outcomes.set(key, `failed: ${(e as Error).message}`))
          .finally(() => void pending.delete(key)),
      );
      run.catch(reject); // only matters if the code was never issued
    });
  }

  const run = c.acquireTokenInteractive({
    scopes,
    authority,
    loginHint: opts.loginHint,
    prompt: opts.loginHint ? undefined : 'select_account',
    openBrowser,
    successTemplate: page('Signed in', 'You can close this window and go back to Claude.'),
    errorTemplate: page('Sign-in failed', 'Go back to Claude: it has the reason.'),
  });
  pending.set(
    key,
    run
      .then((r) => void outcomes.set(key, `signed in as ${r.account?.username}`))
      .catch((e) => void outcomes.set(key, `failed: ${(e as Error).message}`))
      .finally(() => void pending.delete(key)),
  );

  // Give it a moment to fail fast (no browser, wrong client id) or to finish by itself (single sign-on).
  const early = await Promise.race([
    run.then(
      (r) => `done:${r.account?.username}`,
      (e: Error) => `error:${e.message}`,
    ),
    new Promise<string>((r) => setTimeout(() => r('waiting'), 2500)),
  ]);
  if (early.startsWith('error:')) throw new Error(`Sign-in could not start: ${early.slice(6)}. Try auth_sign_in again with device_code true.`);
  if (early.startsWith('done:')) return `Signed in as ${early.slice(5)} for ${groups.join(', ')}. You can use the tools now.`;
  return (
    `A browser window opened to sign in for ${groups.join(', ')} (${authority.split('/').pop()}). ` +
    'Approve it there, then try your request again. If no window appeared, call auth_sign_in again with device_code true.'
  );
}

export function signInStatus() {
  return {
    in_progress: [...pending.keys()].map((k) => k.split('|').slice(0, 2).join(' | ')),
    last_results: [...outcomes.values()],
  };
}

export async function signOutAccount(hint?: string): Promise<string> {
  const account = await resolveAccount(hint);
  await client(authorityFor(tenantForAccount(account))).signOut({ account });
  return `Signed out ${account.username}.`;
}
