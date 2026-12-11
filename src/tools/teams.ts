import { z } from 'zod';
import { defineTool, ToolDef, authFor } from '../tool.js';
import { graph } from '../http.js';
import { GRAPH_BASE } from '../config.js';

const text = z.string().min(1).describe('The message.');
const html = z.boolean().optional().describe('True if the message is HTML. Default: plain text.');
const body = (content: string, isHtml?: boolean) => ({ contentType: isHtml ? 'html' : 'text', content });

export const tools: ToolDef[] = [
  defineTool({
    name: 'teams_list_joined',
    description: 'List the Teams you belong to.',
    group: 'teams_read',
    shape: {},
    handler: async (_a, ctx) => (await graph(authFor(ctx, 'teams_read'), 'GET', '/me/joinedTeams')).value,
  }),
  defineTool({
    name: 'channels_list',
    description: 'List the channels of one team.',
    group: 'teams_read',
    shape: { team_id: z.string().min(1).describe('From teams_list_joined.') },
    handler: async (a, ctx) => (await graph(authFor(ctx, 'teams_read'), 'GET', `/teams/${encodeURIComponent(a.team_id)}/channels`)).value,
  }),
  defineTool({
    name: 'chats_list',
    description: 'List your chats (one-to-one, group and meeting chats) with who is in them.',
    group: 'teams_read',
    shape: { top: z.number().int().min(1).max(50).default(25) },
    handler: async (a, ctx) =>
      (await graph(authFor(ctx, 'teams_read'), 'GET', '/me/chats', { query: { $top: a.top, $expand: 'members' } })).value,
  }),
  defineTool({
    name: 'chat_messages_list',
    description: 'Read the latest messages in one of your chats, newest first.',
    group: 'teams_read',
    shape: { chat_id: z.string().min(1).describe('From chats_list.'), top: z.number().int().min(1).max(50).default(20) },
    handler: async (a, ctx) =>
      (await graph(authFor(ctx, 'teams_read'), 'GET', `/chats/${encodeURIComponent(a.chat_id)}/messages`, { query: { $top: a.top } })).value,
  }),
  defineTool({
    name: 'channel_send_message',
    description: 'Post a new message to a Teams channel as you.',
    group: 'channel_post',
    write: true,
    shape: {
      team_id: z.string().min(1),
      channel_id: z.string().min(1),
      text,
      html,
      subject: z.string().optional(),
    },
    handler: async (a, ctx) =>
      graph(authFor(ctx, 'channel_post'), 'POST', `/teams/${encodeURIComponent(a.team_id)}/channels/${encodeURIComponent(a.channel_id)}/messages`, {
        body: { subject: a.subject, body: body(a.text, a.html) },
      }),
  }),
  defineTool({
    name: 'chat_send_message',
    description: 'Send a message in a chat you already have (use chats_list for its id).',
    group: 'chat_write',
    write: true,
    shape: { chat_id: z.string().min(1), text, html },
    handler: async (a, ctx) =>
      graph(authFor(ctx, 'chat_write'), 'POST', `/chats/${encodeURIComponent(a.chat_id)}/messages`, { body: { body: body(a.text, a.html) } }),
  }),
  defineTool({
    name: 'dm_user',
    description:
      'Send a direct message to one person in your own organization, by email address. Finds your existing chat with them or starts one. The preview names who it would go to.',
    group: 'chat_write',
    write: true,
    shape: { user: z.string().min(1).describe('Their email address (user principal name).'), text, html },
    preview: async (a, ctx) => {
      const u = await graph(authFor(ctx, 'chat_write'), 'GET', `/users/${encodeURIComponent(a.user)}`, { query: { $select: 'id,displayName,mail,userPrincipalName' } });
      return { to: `${u.displayName} <${u.mail ?? u.userPrincipalName}>`, text: a.text };
    },
    handler: async (a, ctx) => {
      const auth = authFor(ctx, 'chat_write');
      const [me, other] = await Promise.all([
        graph(auth, 'GET', '/me', { query: { $select: 'id' } }),
        graph(auth, 'GET', `/users/${encodeURIComponent(a.user)}`, { query: { $select: 'id,displayName' } }),
      ]);
      const member = (id: string) => ({
        '@odata.type': '#microsoft.graph.aadUserConversationMember',
        roles: ['owner'],
        'user@odata.bind': `${GRAPH_BASE}/users('${id}')`,
      });
      // For a one-to-one chat Graph finds the existing chat between the two people rather than making another.
      const chat = await graph(auth, 'POST', '/chats', { body: { chatType: 'oneOnOne', members: [member(me.id), member(other.id)] } });
      const sent = await graph(auth, 'POST', `/chats/${encodeURIComponent(chat.id)}/messages`, { body: { body: body(a.text, a.html) } });
      return { sent: true, to: other.displayName, chat_id: chat.id, message_id: sent.id };
    },
  }),
];
