import { z } from 'zod';
import { defineTool, ToolDef, authFor } from '../tool.js';
import { graph } from '../http.js';

const when = z.string().min(1).describe('Date and time like 2026-10-12T09:00:00 (in the time zone given), or a date like 2026-10-12.');
const startOf = (s: string) => (s.length === 10 ? `${s}T00:00:00` : s);

export const tools: ToolDef[] = [
  defineTool({
    name: 'calendar_list_events',
    description: 'List your calendar events between two times (recurring events are expanded), soonest first.',
    group: 'calendar_read',
    shape: {
      start: when,
      end: when,
      timezone: z.string().default('UTC').describe('A time zone name, e.g. "Central Standard Time" or "UTC". Times in and out use it.'),
      top: z.number().int().min(1).max(100).default(50),
    },
    handler: async (a, ctx) => {
      const r = await graph(authFor(ctx, 'calendar_read'), 'GET', '/me/calendarView', {
        query: {
          startDateTime: startOf(a.start),
          endDateTime: startOf(a.end),
          $top: a.top,
          $orderby: 'start/dateTime',
          $select: 'id,subject,start,end,location,organizer,isAllDay,isOnlineMeeting,onlineMeeting,showAs,webLink',
        },
        headers: { Prefer: `outlook.timezone="${a.timezone}"` },
      });
      return r.value;
    },
  }),
  defineTool({
    name: 'calendar_free_busy',
    description:
      'See when people (or rooms) are free or busy. Gives each one a string with one character per slot: 0 free (or working elsewhere), 1 tentative, 2 busy, 3 out of office, plus their working hours. Event details appear only where the other person lets you see them.',
    group: 'calendar_read',
    shape: {
      emails: z.array(z.string().email()).min(1).describe('Email addresses of the people, distribution lists or rooms.'),
      start: when,
      end: when,
      timezone: z.string().default('UTC'),
      slot_minutes: z.number().int().min(5).max(1440).default(30).describe('Length of one slot in the strings.'),
    },
    handler: async (a, ctx) => {
      const r = await graph(authFor(ctx, 'calendar_read'), 'POST', '/me/calendar/getSchedule', {
        body: {
          schedules: a.emails,
          startTime: { dateTime: startOf(a.start), timeZone: a.timezone },
          endTime: { dateTime: startOf(a.end), timeZone: a.timezone },
          availabilityViewInterval: a.slot_minutes,
        },
        headers: { Prefer: `outlook.timezone="${a.timezone}"` },
      });
      return { legend: '0 free, 1 tentative, 2 busy, 3 out of office', slot_minutes: a.slot_minutes, schedules: r.value };
    },
  }),
];
