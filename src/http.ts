import { DEVOPS_API_VERSION, DEVOPS_ORG, DEVOPS_ORGS_RAW, GRAPH_BASE } from './config.js';
import { getToken, resolveAccount } from './auth.js';
import { parseOrgMap, pickOrg } from './org.js';
import type { GroupName } from './scopes.js';

export type Query = Record<string, string | number | boolean | undefined | null>;

export interface CallOpts {
  query?: Query;
  body?: unknown;
  headers?: Record<string, string>;
}

/** What a tool call is for: the group of scopes it needs and, when more than one account is signed in, which one. */
export interface Ctx {
  account?: string;
}
export interface Auth extends Ctx {
  group: GroupName;
}

export class ApiError extends Error {
  constructor(
    public status: number,
    public code: string | undefined,
    message: string,
    public requestId?: string,
  ) {
    super(message);
  }
}

/** key=value pairs, keys as written ($filter stays $filter), values encoded. */
export function qs(query?: Query): string {
  if (!query) return '';
  return Object.entries(query)
    .filter(([, v]) => v !== undefined && v !== null && v !== '')
    .map(([k, v]) => `${k}=${encodeURIComponent(String(v))}`)
    .join('&');
}

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

async function send(url: string, token: string, method: string, opts: CallOpts): Promise<Response> {
  const headers: Record<string, string> = { Authorization: `Bearer ${token}`, Accept: 'application/json', ...opts.headers };
  let body: string | undefined;
  if (opts.body !== undefined) {
    headers['Content-Type'] = 'application/json';
    body = JSON.stringify(opts.body);
  }
  for (let attempt = 0; ; attempt++) {
    const res = await fetch(url, { method, headers, body });
    if ((res.status === 429 || res.status === 503 || res.status === 504) && attempt === 0) {
      const wait = Math.min(Number(res.headers.get('retry-after')) || 2, 15);
      await sleep(wait * 1000);
      continue;
    }
    return res;
  }
}

async function failure(res: Response): Promise<ApiError> {
  const text = await res.text();
  let code: string | undefined;
  let message = text.slice(0, 500) || res.statusText;
  let requestId = res.headers.get('request-id') ?? res.headers.get('x-vss-e2eid') ?? undefined;
  try {
    const j = JSON.parse(text);
    if (j.error) {
      code = j.error.code;
      message = j.error.message ?? message;
      requestId = j.error.innerError?.['request-id'] ?? requestId;
    } else if (j.message) {
      code = j.typeKey ?? j.errorCode?.toString();
      message = j.message;
    }
  } catch {
    // not JSON: keep the text
  }
  return new ApiError(res.status, code, message, requestId);
}

async function json(res: Response): Promise<any> {
  if (!res.ok) throw await failure(res);
  if (res.status === 204) return { ok: true };
  const text = await res.text();
  return text ? JSON.parse(text) : { ok: true };
}

// ---- Microsoft Graph --------------------------------------------------------------------------------------------

export async function graph(auth: Auth, method: string, path: string, opts: CallOpts = {}): Promise<any> {
  const token = await getToken(auth.account, auth.group);
  const q = qs(opts.query);
  const url = path.startsWith('http') ? path : `${GRAPH_BASE}${path}${q ? (path.includes('?') ? '&' : '?') + q : ''}`;
  return json(await send(url, token, method, opts));
}

/** A raw response body (file contents). Follows Graph's redirect to the file's own address, which carries its own access. */
export async function graphBytes(auth: Auth, path: string): Promise<{ bytes: Uint8Array; contentType: string }> {
  const token = await getToken(auth.account, auth.group);
  const res = await send(`${GRAPH_BASE}${path}`, token, 'GET', { headers: { Accept: '*/*' } });
  if (!res.ok) throw await failure(res);
  return { bytes: new Uint8Array(await res.arrayBuffer()), contentType: res.headers.get('content-type') ?? '' };
}

/** All the pages of a collection, up to max items. */
export async function graphAll(auth: Auth, path: string, opts: CallOpts = {}, max = 100): Promise<{ value: any[]; more: boolean }> {
  const value: any[] = [];
  let page = await graph(auth, 'GET', path, opts);
  for (;;) {
    value.push(...(page.value ?? []));
    if (value.length >= max) return { value: value.slice(0, max), more: value.length > max || Boolean(page['@odata.nextLink']) };
    if (!page['@odata.nextLink']) return { value, more: false };
    page = await graph(auth, 'GET', page['@odata.nextLink'], { headers: opts.headers });
  }
}

// ---- Azure DevOps -----------------------------------------------------------------------------------------------

/** The Azure DevOps organization for this call: the one named, else the signed-in account's own, else the server default. */
export async function devopsOrg(org: string | undefined, accountHint?: string): Promise<string> {
  if (org) return org;
  const who = await resolveAccount(accountHint);
  const picked = pickOrg(parseOrgMap(DEVOPS_ORGS_RAW), who, undefined, DEVOPS_ORG);
  if (!picked) {
    throw new Error(
      `No Azure DevOps organization is set for ${who.username}. Name one (organization argument), or set M365_DEVOPS_ORGS (e.g. {"@company.com":"MyOrg"}) or AZURE_DEVOPS_ORG for this server.`,
    );
  }
  return picked;
}

export async function ado(auth: Auth, method: string, org: string | undefined, path: string, opts: CallOpts = {}): Promise<any> {
  const token = await getToken(auth.account, auth.group);
  const q = qs({ ...opts.query, 'api-version': DEVOPS_API_VERSION });
  const url = `https://dev.azure.com/${encodeURIComponent(await devopsOrg(org, auth.account))}${path}?${q}`;
  return json(await send(url, token, method, opts));
}
