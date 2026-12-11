import { z } from 'zod';
import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { MAX_RESULT_CHARS } from './config.js';
import { GROUPS, GroupName } from './scopes.js';
import { ApiError, Auth, Ctx } from './http.js';
import { NeedsSignInError, isPersonalAccount, resolveAccount } from './auth.js';

export interface ToolDef {
  name: string;
  description: string;
  /** The scope group the tool needs (null: it needs no Microsoft sign-in). */
  group: GroupName | null;
  /** A tool that changes something outside this server. It previews unless called with confirm: true. */
  write: boolean;
  /** It calls something Microsoft offers only to work or school accounts, even though its group works for personal ones. */
  workOnly: boolean;
  shape: z.ZodRawShape;
  preview?: (args: any, ctx: Ctx) => Promise<unknown>;
  handler: (args: any, ctx: Ctx) => Promise<unknown>;
}

export function defineTool<S extends z.ZodRawShape>(def: {
  name: string;
  description: string;
  group: GroupName | null;
  write?: boolean;
  workOnly?: boolean;
  shape: S;
  preview?: (args: z.infer<z.ZodObject<S>>, ctx: Ctx) => Promise<unknown>;
  handler: (args: z.infer<z.ZodObject<S>>, ctx: Ctx) => Promise<unknown>;
}): ToolDef {
  return { ...def, write: def.write ?? false, workOnly: def.workOnly ?? false } as unknown as ToolDef;
}

export const authFor = (ctx: Ctx, group: GroupName): Auth => ({ account: ctx.account, group });

export function ok(value: unknown) {
  let text = typeof value === 'string' ? value : JSON.stringify(value, null, 2);
  if (text.length > MAX_RESULT_CHARS) text = `${text.slice(0, MAX_RESULT_CHARS)}\n…[cut: ${text.length} characters in all; narrow the request]`;
  return { content: [{ type: 'text' as const, text }] };
}

export function fail(message: string) {
  return { isError: true, content: [{ type: 'text' as const, text: message }] };
}

function explain(e: unknown): string {
  if (e instanceof NeedsSignInError) return e.message;
  if (e instanceof ApiError) {
    const hint =
      e.status === 403
        ? ' (Usually the scope is not approved in this tenant, a tenant setting blocks it, or you have no access to that item.)'
        : e.status === 401
          ? ' (The sign-in was not accepted for this service: sign in again.)'
          : '';
    return `${e.status}${e.code ? ` ${e.code}` : ''}: ${e.message}${e.requestId ? ` [request ${e.requestId}]` : ''}${hint}`;
  }
  return e instanceof Error ? e.message : String(e);
}

const accountArg = z
  .string()
  .optional()
  .describe('Which signed-in account to use (its username). Only needed when more than one account is signed in.');
const confirmArg = z
  .boolean()
  .optional()
  .describe('Must be true to actually do it. Without it, nothing is changed and you get a preview of what would happen.');

export function registerAll(server: McpServer, tools: ToolDef[]): void {
  const seen = new Set<string>();
  for (const def of tools) {
    if (seen.has(def.name)) throw new Error(`Two tools are named ${def.name}.`);
    seen.add(def.name);
    const shape: z.ZodRawShape = {
      ...def.shape,
      ...(def.group ? { account: accountArg } : {}),
      ...(def.write ? { confirm: confirmArg } : {}),
    };
    const needs = def.group ? ` [Needs: ${def.group}: ${GROUPS[def.group].scopes.join(', ')}]` : '';
    const workOnly = def.workOnly || (def.group !== null && !GROUPS[def.group].personal);
    const only = workOnly ? ' [Work or school accounts only.]' : '';
    const writes = def.write ? ' [Changes something: previews unless confirm is true.]' : '';
    server.registerTool(
      def.name,
      {
        description: `${def.description}${needs}${only}${writes}`,
        inputSchema: shape,
        annotations: { readOnlyHint: !def.write, destructiveHint: false, openWorldHint: true },
      },
      (async (args: Record<string, unknown>) => {
        const ctx: Ctx = { account: typeof args.account === 'string' ? args.account : undefined };
        try {
          if (def.write && args.confirm !== true) {
            const { account: _a, confirm: _c, ...rest } = args;
            const would = def.preview ? await def.preview(rest, ctx) : rest;
            return ok({
              dry_run: true,
              message: 'Nothing was changed. Call again with confirm: true to do it.',
              would,
            });
          }
          if (workOnly) {
            const who = await resolveAccount(ctx.account);
            if (isPersonalAccount(who)) {
              return fail(`${def.name} works only for work or school accounts, and ${who.username} is a personal Microsoft account.`);
            }
          }
          return ok(await def.handler(args, ctx));
        } catch (e) {
          return fail(explain(e));
        }
      }) as any,
    );
  }
}

/** Email addresses as Graph recipients. */
export const recipients = (list?: string[]) => (list ?? []).map((address) => ({ emailAddress: { address } }));
