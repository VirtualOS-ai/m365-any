import os from 'node:os';
import path from 'node:path';

/** The Entra app registration's client id (a public client). Required to sign in; see scripts/register-app.mjs. */
export const CLIENT_ID = process.env.M365_CLIENT_ID ?? '';

/**
 * The tenant to sign in to when none is named. "common" lets work, school and personal Microsoft accounts sign in;
 * "organizations" only work or school accounts; or one tenant's id or domain. auth_sign_in's personal option uses
 * "consumers" whatever this is.
 */
export const DEFAULT_TENANT = process.env.M365_TENANT || 'common';

/** Default Azure DevOps organization, used when a call names none and the signed-in account has none of its own. */
export const DEVOPS_ORG = process.env.AZURE_DEVOPS_ORG ?? '';

/** JSON from an account, tenant or @domain to its Azure DevOps organization (see org.ts). */
export const DEVOPS_ORGS_RAW = process.env.M365_DEVOPS_ORGS;

export const DATA_DIR =
  process.env.M365_ANY_HOME ?? path.join(process.env.APPDATA ?? path.join(os.homedir(), '.config'), 'm365-any');
export const TOKEN_CACHE_FILE = path.join(DATA_DIR, 'token-cache.json');
export const DOWNLOAD_DIR = path.join(DATA_DIR, 'downloads');

export const LOGIN_HOST = 'https://login.microsoftonline.com';
export const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';
export const GRAPH_RESOURCE = 'https://graph.microsoft.com';
/** Azure DevOps' resource id in Entra. */
export const DEVOPS_RESOURCE = '499b84ac-1321-427f-aa17-267ca6975798';
export const DEVOPS_API_VERSION = '7.1';

/** A tool's JSON result is cut to this many characters, with a note. */
export const MAX_RESULT_CHARS = 60_000;
