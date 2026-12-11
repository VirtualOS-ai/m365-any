import { z } from 'zod';
import { defineTool, ToolDef } from '../tool.js';
import { GROUPS, GroupName } from '../scopes.js';
import { describeAccount, listAccounts, signInStatus, signOutAccount, startSignIn } from '../auth.js';
import { DEVOPS_ORG, DEVOPS_ORGS_RAW } from '../config.js';
import { parseOrgMap, pickOrg } from '../org.js';

const NAMES = Object.keys(GROUPS) as [GroupName, ...GroupName[]];

export const tools: ToolDef[] = [
  defineTool({
    name: 'auth_groups',
    description:
      'List the permission groups this server can ask for, what each one lets the tools do, and whether personal Microsoft accounts can use it. Every group is one you can approve yourself (no administrator).',
    group: null,
    shape: {},
    handler: async () =>
      Object.entries(GROUPS).map(([name, g]) => ({ group: name, service: g.resource === 'graph' ? 'Microsoft 365' : 'Azure DevOps', scopes: g.scopes, about: g.about, personal_accounts: g.personal })),
  }),
  defineTool({
    name: 'auth_list_accounts',
    description: 'Show which accounts are signed in (any tenant) and whether a sign-in is waiting for you to finish in a browser.',
    group: null,
    shape: {},
    handler: async () => {
      const map = parseOrgMap(DEVOPS_ORGS_RAW);
      return {
        accounts: (await listAccounts()).map((a) => ({
          ...describeAccount(a),
          azure_devops_organization: pickOrg(map, a, undefined, DEVOPS_ORG) ?? null,
        })),
        sign_in: signInStatus(),
      };
    },
  }),
  defineTool({
    name: 'auth_sign_in',
    description:
      'Sign in, or approve more permission groups for an account. Opens a browser window and returns at once; approve there, then retry your request. Works for work or school accounts in any tenant, and for personal Microsoft accounts (Outlook.com, Hotmail, Live, or your own domain on Outlook.com): for those set personal true and use only groups auth_groups marks personal_accounts. Microsoft 365 groups and Azure DevOps groups are separate sign-ins.',
    group: null,
    shape: {
      groups: z.array(z.enum(NAMES)).default(['base']).describe('The permission groups to approve (see auth_groups). Start with base.'),
      tenant: z.string().optional().describe('A tenant id or domain to sign in to. Leave out to let the account choose its own.'),
      login_hint: z.string().optional().describe('The account to sign in as, e.g. you@company.com.'),
      device_code: z.boolean().optional().describe('Use a code you type at microsoft.com/devicelogin instead of opening a browser here.'),
      personal: z
        .boolean()
        .optional()
        .describe('A personal Microsoft account (Outlook.com, Hotmail, Live, or your own domain on Outlook.com), not a work or school one.'),
    },
    handler: async (a) => startSignIn({ groups: a.groups, tenant: a.tenant, loginHint: a.login_hint, deviceCode: a.device_code, personal: a.personal }),
  }),
  defineTool({
    name: 'auth_sign_out',
    description: 'Remove one account\'s saved sign-in from this computer.',
    group: null,
    shape: { account: z.string().optional().describe('The account\'s username. Only needed when more than one is signed in.') },
    handler: async (a) => signOutAccount(a.account),
  }),
];
