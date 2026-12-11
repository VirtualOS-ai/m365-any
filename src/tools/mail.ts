import { z } from 'zod';
import { defineTool, ToolDef, authFor, recipients } from '../tool.js';
import { graph } from '../http.js';

const LIST_FIELDS = 'id,subject,from,receivedDateTime,isRead,hasAttachments,bodyPreview,importance,webLink,conversationId';

const messageShape = {
  to: z.array(z.string().email()).min(1).describe('Recipients\' email addresses.'),
  cc: z.array(z.string().email()).optional(),
  bcc: z.array(z.string().email()).optional(),
  subject: z.string().min(1),
  body: z.string().min(1).describe('The message text.'),
  html: z.boolean().optional().describe('True if the body is HTML. Default: plain text.'),
};

const toMessage = (a: { to: string[]; cc?: string[]; bcc?: string[]; subject: string; body: string; html?: boolean }) => ({
  subject: a.subject,
  body: { contentType: a.html ? 'HTML' : 'Text', content: a.body },
  toRecipients: recipients(a.to),
  ccRecipients: recipients(a.cc),
  bccRecipients: recipients(a.bcc),
});

export const tools: ToolDef[] = [
  defineTool({
    name: 'mail_list',
    description:
      'List messages in a mail folder, newest first, or search your mail. With search, results are by relevance and the unread filter is ignored.',
    group: 'mail_read',
    shape: {
      folder: z.string().default('inbox').describe('A folder name such as inbox, sentitems, drafts, or a folder id.'),
      top: z.number().int().min(1).max(50).default(15),
      unread_only: z.boolean().optional(),
      search: z.string().optional().describe('Words to search for. Without it, the list is newest first.'),
    },
    handler: async (a, ctx) => {
      const query: Record<string, string | number> = { $top: a.top, $select: LIST_FIELDS };
      if (a.search) query.$search = `"${a.search.replace(/"/g, ' ')}"`;
      else {
        query.$orderby = 'receivedDateTime desc';
        if (a.unread_only) query.$filter = 'isRead eq false';
      }
      const r = await graph(authFor(ctx, 'mail_read'), 'GET', `/me/mailFolders/${encodeURIComponent(a.folder)}/messages`, { query });
      return r.value;
    },
  }),
  defineTool({
    name: 'mail_get',
    description: 'Read one message in full (as plain text), with its recipients.',
    group: 'mail_read',
    shape: { id: z.string().min(1).describe('The message id from mail_list.') },
    handler: async (a, ctx) =>
      graph(authFor(ctx, 'mail_read'), 'GET', `/me/messages/${encodeURIComponent(a.id)}`, {
        query: { $select: 'id,subject,from,toRecipients,ccRecipients,receivedDateTime,body,hasAttachments,webLink,conversationId' },
        headers: { Prefer: 'outlook.body-content-type="text"' },
      }),
  }),
  defineTool({
    name: 'mail_create_draft',
    description: 'Save a draft in your Drafts folder. Sends nothing. Use mail_send_draft to send it.',
    group: 'mail_send',
    shape: messageShape,
    handler: async (a, ctx) => {
      const d = await graph(authFor(ctx, 'mail_send'), 'POST', '/me/messages', { body: toMessage(a) });
      return { draft_id: d.id, subject: d.subject, web_link: d.webLink };
    },
  }),
  defineTool({
    name: 'mail_send_draft',
    description: 'Send a draft you saved earlier.',
    group: 'mail_send',
    write: true,
    shape: { draft_id: z.string().min(1) },
    preview: async (a, ctx) => {
      const d = await graph(authFor(ctx, 'mail_send'), 'GET', `/me/messages/${encodeURIComponent(a.draft_id)}`, {
        query: { $select: 'subject,toRecipients,ccRecipients,bccRecipients,bodyPreview,isDraft' },
      });
      return { subject: d.subject, to: d.toRecipients, cc: d.ccRecipients, bcc: d.bccRecipients, starts: d.bodyPreview, is_draft: d.isDraft };
    },
    handler: async (a, ctx) => {
      await graph(authFor(ctx, 'mail_send'), 'POST', `/me/messages/${encodeURIComponent(a.draft_id)}/send`);
      return { sent: true };
    },
  }),
  defineTool({
    name: 'mail_send',
    description: 'Send an email as you, straight away.',
    group: 'mail_send',
    write: true,
    shape: messageShape,
    handler: async (a, ctx) => {
      await graph(authFor(ctx, 'mail_send'), 'POST', '/me/sendMail', { body: { message: toMessage(a), saveToSentItems: true } });
      return { sent: true, to: a.to, cc: a.cc ?? [], subject: a.subject };
    },
  }),
];
