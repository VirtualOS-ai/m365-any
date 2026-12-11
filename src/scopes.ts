import { DEVOPS_RESOURCE, GRAPH_RESOURCE } from './config.js';

/**
 * Scope groups. A tool names the one group it needs; signing in asks for a group's scopes only when it is first used
 * (incremental consent), so nothing is requested that no tool you use needs.
 *
 * EVERY scope here is one Microsoft marks user-consent: no administrator has to approve it (a tenant's own policy can
 * still tighten that). scripts/check-scopes.mjs re-checks this against Microsoft's definitions.
 * Deliberately NOT here, because they need an administrator: reading channel messages (ChannelMessage.Read.All),
 * meeting transcripts (OnlineMeetingTranscript.Read.All), and full directory reads (User.Read.All, Directory.Read.All).
 *
 * `personal` says whether Microsoft offers the group's scopes to personal Microsoft accounts (Outlook.com, Hotmail,
 * Live). Teams, SharePoint, the directory and Azure DevOps are for work or school accounts only.
 */
export interface ScopeGroup {
  resource: 'graph' | 'devops';
  scopes: string[];
  about: string;
  personal: boolean;
}

export const GROUPS = {
  base: { resource: 'graph', scopes: ['User.Read'], about: 'Who you are (your profile). Needed to sign in.', personal: true },
  directory: {
    resource: 'graph',
    scopes: ['User.ReadBasic.All', 'People.Read'],
    about: 'Find people: names, email addresses and the people you work with most.',
    personal: false,
  },
  mail_read: { resource: 'graph', scopes: ['Mail.Read'], about: 'Read your mail.', personal: true },
  mail_send: {
    resource: 'graph',
    scopes: ['Mail.ReadWrite', 'Mail.Send'],
    about: 'Create drafts and send mail as you.',
    personal: true,
  },
  calendar_read: {
    resource: 'graph',
    scopes: ['Calendars.Read'],
    about: 'Read your calendar, and other people\'s free/busy.',
    personal: true,
  },
  calendar_write: {
    resource: 'graph',
    scopes: ['Calendars.ReadWrite'],
    about: 'Create and change events in your calendar, and accept or decline meeting invitations. Nothing is deleted.',
    personal: true,
  },
  todo: {
    resource: 'graph',
    scopes: ['Tasks.ReadWrite'],
    about: 'Read and write Microsoft To Do and Planner tasks, including assigning Planner tasks.',
    personal: true,
  },
  files_read: {
    resource: 'graph',
    scopes: ['Files.Read'],
    about: 'Read the files in your own OneDrive.',
    personal: true,
  },
  teams_read: {
    resource: 'graph',
    scopes: ['Team.ReadBasic.All', 'Channel.ReadBasic.All', 'Chat.Read', 'ChatMessage.Read'],
    about: 'List your teams, channels and chats, and read your chat messages (not channel messages).',
    personal: false,
  },
  chat_write: {
    resource: 'graph',
    scopes: ['Chat.Create', 'Chat.ReadWrite', 'ChatMessage.Send', 'User.ReadBasic.All'],
    about: 'Start chats and send direct messages as you.',
    personal: false,
  },
  channel_post: {
    resource: 'graph',
    scopes: ['ChannelMessage.Send'],
    about: 'Post to a Teams channel as you.',
    personal: false,
  },
  sharepoint_read: {
    resource: 'graph',
    scopes: ['Sites.Read.All', 'Files.Read.All'],
    about: 'Find SharePoint sites and read their lists and documents.',
    personal: false,
  },
  sharepoint_write: {
    resource: 'graph',
    scopes: ['Sites.ReadWrite.All'],
    about: 'Add and change SharePoint list items.',
    personal: false,
  },
  sharepoint_manage: {
    resource: 'graph',
    scopes: ['Sites.Manage.All'],
    about: 'Create SharePoint lists, and add and change their columns. Nothing is deleted.',
    personal: false,
  },
  devops_read: {
    resource: 'devops',
    scopes: ['vso.code', 'vso.project'],
    about: 'Read Azure DevOps Git: projects, repositories, branches, commits, files and pull requests.',
    personal: false,
  },
  devops_write: {
    resource: 'devops',
    scopes: ['vso.code_write'],
    about: 'Open Azure DevOps pull requests and comment on them. No push, merge or delete.',
    personal: false,
  },
} as const satisfies Record<string, ScopeGroup>;

export type GroupName = keyof typeof GROUPS;

export function isGroupName(name: string): name is GroupName {
  return Object.prototype.hasOwnProperty.call(GROUPS, name);
}

/** The groups a personal Microsoft account can use. */
export const PERSONAL_GROUPS = (Object.keys(GROUPS) as GroupName[]).filter((g) => GROUPS[g].personal);

/** The fully qualified scope strings to request for these groups. All groups must be for the same resource. */
export function qualifiedScopes(groups: GroupName[]): string[] {
  const resources = new Set(groups.map((g) => GROUPS[g].resource));
  if (resources.size > 1) {
    throw new Error('Graph groups and Azure DevOps groups are separate sign-ins: sign in to them in separate calls.');
  }
  const scopes = new Set<string>();
  for (const g of groups) {
    const { resource, scopes: list } = GROUPS[g];
    for (const s of list) scopes.add(resource === 'graph' ? `${GRAPH_RESOURCE}/${s}` : `${DEVOPS_RESOURCE}/${s}`);
  }
  return [...scopes];
}
