/**
 * Which Azure DevOps organization a call is for. In order:
 *  1. the organization named in the call,
 *  2. the one set for the signed-in account (M365_DEVOPS_ORGS),
 *  3. the server's default (AZURE_DEVOPS_ORG).
 *
 * M365_DEVOPS_ORGS is JSON from an account to an organization. A key is an account's username ("you@company.com"), a
 * tenant id, or an email domain written with a leading @ ("@company.com").
 */
export type OrgMap = Record<string, string>;

export function parseOrgMap(raw: string | undefined): OrgMap {
  if (!raw) return {};
  try {
    const v = JSON.parse(raw);
    if (v && typeof v === 'object' && !Array.isArray(v)) {
      return Object.fromEntries(Object.entries(v).filter(([, o]) => typeof o === 'string' && o) as [string, string][]);
    }
  } catch {
    // fall through
  }
  throw new Error('M365_DEVOPS_ORGS must be JSON like {"@company.com":"MyOrg"}.');
}

export function pickOrg(
  map: OrgMap,
  who: { username: string; tenantId: string },
  explicit?: string,
  fallback?: string,
): string | undefined {
  if (explicit) return explicit;
  const user = who.username.toLowerCase();
  const tenant = who.tenantId.toLowerCase();
  // An exact account beats a tenant, which beats a domain.
  for (const [k, org] of Object.entries(map)) if (k.toLowerCase() === user) return org;
  for (const [k, org] of Object.entries(map)) if (k.toLowerCase() === tenant) return org;
  for (const [k, org] of Object.entries(map)) if (k.startsWith('@') && user.endsWith(k.toLowerCase())) return org;
  return fallback || undefined;
}
