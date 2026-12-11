import { z } from 'zod';
import { defineTool, ToolDef, authFor } from '../tool.js';
import { graph, Ctx } from '../http.js';

const PLANNER_ASSIGNMENT = { '@odata.type': '#microsoft.graph.plannerAssignment', orderHint: ' !' };
const dayAt = (d: string) => (d.length === 10 ? `${d}T12:00:00Z` : d);

/** A person given as an id or as an email address, as an id. Emails are looked up in the directory. */
async function userId(ctx: Ctx, who: string): Promise<string> {
  if (!who.includes('@')) return who;
  const u = await graph(authFor(ctx, 'directory'), 'GET', `/users/${encodeURIComponent(who)}`, { query: { $select: 'id' } });
  return u.id;
}

export const tools: ToolDef[] = [
  // ---- Microsoft To Do (your own lists; To Do has no assigning other people) ----
  defineTool({
    name: 'todo_list_lists',
    description: 'List your Microsoft To Do lists.',
    group: 'todo',
    shape: {},
    handler: async (_a, ctx) => (await graph(authFor(ctx, 'todo'), 'GET', '/me/todo/lists')).value,
  }),
  defineTool({
    name: 'todo_list_tasks',
    description: 'List the tasks in one To Do list. Open tasks only unless include_completed is true.',
    group: 'todo',
    shape: {
      list_id: z.string().min(1).describe('From todo_list_lists.'),
      include_completed: z.boolean().optional(),
      top: z.number().int().min(1).max(100).default(50),
    },
    handler: async (a, ctx) =>
      (
        await graph(authFor(ctx, 'todo'), 'GET', `/me/todo/lists/${encodeURIComponent(a.list_id)}/tasks`, {
          query: { $top: a.top, $filter: a.include_completed ? undefined : "status ne 'completed'" },
        })
      ).value,
  }),
  defineTool({
    name: 'todo_create_task',
    description: 'Add a task to one of your To Do lists.',
    group: 'todo',
    write: true,
    shape: {
      list_id: z.string().min(1),
      title: z.string().min(1),
      notes: z.string().optional(),
      due: z.string().optional().describe('A date like 2026-10-20.'),
      importance: z.enum(['low', 'normal', 'high']).optional(),
    },
    handler: async (a, ctx) =>
      graph(authFor(ctx, 'todo'), 'POST', `/me/todo/lists/${encodeURIComponent(a.list_id)}/tasks`, {
        body: {
          title: a.title,
          importance: a.importance,
          body: a.notes ? { contentType: 'text', content: a.notes } : undefined,
          dueDateTime: a.due ? { dateTime: a.due.length === 10 ? `${a.due}T00:00:00` : a.due, timeZone: 'UTC' } : undefined,
        },
      }),
  }),
  defineTool({
    name: 'todo_update_task',
    description: 'Change a To Do task: its title, notes, due date, importance, or mark it done or not started.',
    group: 'todo',
    write: true,
    shape: {
      list_id: z.string().min(1),
      task_id: z.string().min(1),
      title: z.string().optional(),
      notes: z.string().optional(),
      due: z.string().optional().describe('A date like 2026-10-20.'),
      importance: z.enum(['low', 'normal', 'high']).optional(),
      status: z.enum(['notStarted', 'inProgress', 'completed']).optional(),
    },
    handler: async (a, ctx) =>
      graph(authFor(ctx, 'todo'), 'PATCH', `/me/todo/lists/${encodeURIComponent(a.list_id)}/tasks/${encodeURIComponent(a.task_id)}`, {
        body: {
          title: a.title,
          importance: a.importance,
          status: a.status,
          body: a.notes ? { contentType: 'text', content: a.notes } : undefined,
          dueDateTime: a.due ? { dateTime: a.due.length === 10 ? `${a.due}T00:00:00` : a.due, timeZone: 'UTC' } : undefined,
        },
      }),
  }),

  // ---- Planner (shared plans; tasks can be assigned to people) ----
  defineTool({
    name: 'planner_my_tasks',
    workOnly: true,
    description: 'List the Planner tasks assigned to you.',
    group: 'todo',
    shape: {},
    handler: async (_a, ctx) => (await graph(authFor(ctx, 'todo'), 'GET', '/me/planner/tasks')).value,
  }),
  defineTool({
    name: 'planner_plan_tasks',
    workOnly: true,
    description: 'List the tasks in one Planner plan, and the plan\'s buckets.',
    group: 'todo',
    shape: { plan_id: z.string().min(1) },
    handler: async (a, ctx) => {
      const auth = authFor(ctx, 'todo');
      const id = encodeURIComponent(a.plan_id);
      const [tasks, buckets] = await Promise.all([
        graph(auth, 'GET', `/planner/plans/${id}/tasks`),
        graph(auth, 'GET', `/planner/plans/${id}/buckets`),
      ]);
      return { buckets: buckets.value, tasks: tasks.value };
    },
  }),
  defineTool({
    name: 'planner_create_task',
    workOnly: true,
    description: 'Create a Planner task in a plan, optionally assigned to people (given by email address or id). They must belong to the plan.',
    group: 'todo',
    write: true,
    shape: {
      plan_id: z.string().min(1),
      bucket_id: z.string().optional().describe('A bucket in the plan (planner_plan_tasks lists them).'),
      title: z.string().min(1),
      assignees: z.array(z.string()).optional().describe('Email addresses or ids.'),
      due: z.string().optional().describe('A date like 2026-10-20.'),
    },
    handler: async (a, ctx) => {
      const assignments: Record<string, unknown> = {};
      for (const who of a.assignees ?? []) assignments[await userId(ctx, who)] = PLANNER_ASSIGNMENT;
      return graph(authFor(ctx, 'todo'), 'POST', '/planner/tasks', {
        body: {
          planId: a.plan_id,
          bucketId: a.bucket_id,
          title: a.title,
          dueDateTime: a.due ? dayAt(a.due) : undefined,
          assignments: Object.keys(assignments).length ? assignments : undefined,
        },
      });
    },
  }),
  defineTool({
    name: 'planner_assign_task',
    workOnly: true,
    description: 'Assign a Planner task to people, or take people off it. Give email addresses or ids.',
    group: 'todo',
    write: true,
    shape: {
      task_id: z.string().min(1),
      add: z.array(z.string()).optional().describe('People to assign.'),
      remove: z.array(z.string()).optional().describe('People to take off.'),
    },
    handler: async (a, ctx) => {
      const auth = authFor(ctx, 'todo');
      const current = await graph(auth, 'GET', `/planner/tasks/${encodeURIComponent(a.task_id)}`);
      const assignments: Record<string, unknown> = {};
      for (const who of a.add ?? []) assignments[await userId(ctx, who)] = PLANNER_ASSIGNMENT;
      for (const who of a.remove ?? []) assignments[await userId(ctx, who)] = null;
      return graph(auth, 'PATCH', `/planner/tasks/${encodeURIComponent(a.task_id)}`, {
        body: { assignments },
        headers: { 'If-Match': current['@odata.etag'], Prefer: 'return=representation' },
      });
    },
  }),
];
