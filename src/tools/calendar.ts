import { z } from 'zod';
import { defineTool, ToolDef, authFor } from '../tool.js';
import { graph } from '../http.js';

const when = z.string().min(1).describe('Date and time like 2026-10-12T09:00:00 (in the time zone given), or a date like 2026-10-12.');
const startOf = (s: string) => (s.length === 10 ? `${s}T00:00:00` : s);
const tz = z.string().default('UTC').describe('A time zone name, e.g. "Eastern Standard Time" or "UTC". Times in and out use it.');
const eventId = z.string().min(1).describe('An event id from calendar_list_events.');
const emails = z.array(z.string().email());
const SHOW_AS = ['free', 'tentative', 'busy', 'oof', 'workingElsewhere'] as const;
const SELECT = 'id,subject,start,end,isAllDay,location,organizer,attendees,showAs,isOnlineMeeting,onlineMeeting,responseStatus,isOrganizer,isCancelled,type,webLink';
const inZone = (timezone: string) => ({ Prefer: `outlook.timezone="${timezone}"` });
const seg = (s: string) => encodeURIComponent(s);

/** The day after a YYYY-MM-DD date. */
export function nextDay(date: string): string {
  const d = new Date(`${date.slice(0, 10)}T00:00:00Z`);
  if (Number.isNaN(d.getTime())) throw new Error(`"${date}" is not a date like 2026-10-12.`);
  d.setUTCDate(d.getUTCDate() + 1);
  return d.toISOString().slice(0, 10);
}

interface Times {
  start?: string;
  end?: string;
  timezone: string;
  all_day?: boolean;
}

/**
 * start and end as Graph wants them. An all-day event runs from midnight on its first day to midnight after its last
 * day, so `end` here is the last day itself (the same as start for a one-day event).
 */
export function eventTimes(a: Times, requireBoth: boolean): Record<string, unknown> {
  if (a.all_day) {
    if (!a.start) throw new Error('An all-day event needs start (its first day).');
    const first = a.start.slice(0, 10);
    const last = (a.end ?? a.start).slice(0, 10);
    if (last < first) throw new Error('end (the last day) is before start.');
    return {
      isAllDay: true,
      start: { dateTime: `${first}T00:00:00`, timeZone: a.timezone },
      end: { dateTime: `${nextDay(last)}T00:00:00`, timeZone: a.timezone },
    };
  }
  if (requireBoth && (!a.start || !a.end)) throw new Error('A timed event needs start and end (or set all_day: true and give dates).');
  const out: Record<string, unknown> = {};
  if (a.all_day === false) out.isAllDay = false;
  if (a.start) out.start = { dateTime: startOf(a.start), timeZone: a.timezone };
  if (a.end) out.end = { dateTime: startOf(a.end), timeZone: a.timezone };
  return out;
}

const attendee = (address: string, type: 'required' | 'optional') => ({ emailAddress: { address }, type });

interface EventFields extends Times {
  subject?: string;
  location?: string;
  body?: string;
  online_meeting?: boolean;
  show_as?: (typeof SHOW_AS)[number];
  reminder_minutes?: number;
}

/** The fields common to creating and changing an event. Leaves out what was not given. */
function eventFields(a: EventFields, requireBoth: boolean): Record<string, unknown> {
  const out: Record<string, unknown> = {
    subject: a.subject,
    ...eventTimes(a, requireBoth),
    location: a.location === undefined ? undefined : { displayName: a.location },
    body: a.body === undefined ? undefined : { contentType: 'text', content: a.body },
    showAs: a.show_as,
    isOnlineMeeting: a.online_meeting ? true : undefined,
    onlineMeetingProvider: a.online_meeting ? 'teamsForBusiness' : undefined,
    isReminderOn: a.reminder_minutes === undefined ? undefined : true,
    reminderMinutesBeforeStart: a.reminder_minutes,
  };
  for (const k of Object.keys(out)) if (out[k] === undefined) delete out[k];
  return out;
}

/** The body of a new event. */
export function newEvent(a: EventFields & { subject: string; attendees?: string[]; optional_attendees?: string[] }) {
  const people = [...(a.attendees ?? []).map((x) => attendee(x, 'required')), ...(a.optional_attendees ?? []).map((x) => attendee(x, 'optional'))];
  return { ...eventFields(a, true), ...(people.length ? { attendees: people } : {}) };
}

export const tidyEvent = (e: any) => ({
  id: e.id,
  subject: e.subject,
  start: e.start,
  end: e.end,
  is_all_day: e.isAllDay,
  location: e.location?.displayName || undefined,
  organizer: e.organizer?.emailAddress?.address,
  is_organizer: e.isOrganizer,
  your_response: e.responseStatus?.response,
  attendees: e.attendees?.map((x: any) => ({ email: x.emailAddress?.address, name: x.emailAddress?.name, type: x.type, response: x.status?.response })),
  show_as: e.showAs,
  online_meeting_url: e.onlineMeeting?.joinUrl,
  is_cancelled: e.isCancelled,
  type: e.type,
  web_link: e.webLink,
  body: e.body?.content,
});

const createShape = {
  subject: z.string().min(1),
  start: when,
  end: when.optional().describe('Required for a timed event. For an all-day event, the last day (leave it out for one day).'),
  timezone: tz,
  all_day: z.boolean().optional().describe('An all-day event: give start (and end) as dates like 2026-10-12.'),
  location: z.string().optional(),
  body: z.string().optional().describe('The event\'s notes, as plain text.'),
  attendees: emails.optional().describe('Required attendees, by email address. They get an invitation.'),
  optional_attendees: emails.optional().describe('Optional attendees, by email address. They get an invitation.'),
  online_meeting: z.boolean().optional().describe('Add a Teams meeting link.'),
  show_as: z.enum(SHOW_AS).optional(),
  reminder_minutes: z.number().int().min(0).max(40320).optional().describe('Remind you this many minutes before it starts.'),
};

const updateShape = {
  event_id: eventId,
  subject: z.string().min(1).optional(),
  start: when.optional(),
  end: when.optional().describe('For an all-day event, the last day.'),
  timezone: tz,
  all_day: z.boolean().optional().describe('Make it all-day (give start, and end for more than one day, as dates), or false to make it timed (give start and end).'),
  location: z.string().optional(),
  body: z.string().optional().describe('New notes, as plain text. They replace the old notes.'),
  add_attendees: emails.optional().describe('Required attendees to add, by email address.'),
  add_optional_attendees: emails.optional().describe('Optional attendees to add, by email address.'),
  remove_attendees: emails.optional().describe('Attendees to take off, by email address.'),
  online_meeting: z.literal(true).optional().describe('true adds a Teams meeting link.'),
  show_as: z.enum(SHOW_AS).optional(),
  reminder_minutes: z.number().int().min(0).max(40320).optional(),
};
type UpdateArgs = z.infer<z.ZodObject<typeof updateShape>>;

/** What calendar_update_event would change, apart from the attendee list. Throws when nothing would change. */
export function eventChanges(a: UpdateArgs) {
  const fields = eventFields(a, false);
  const add = [...(a.add_attendees ?? []).map((x) => attendee(x, 'required')), ...(a.add_optional_attendees ?? []).map((x) => attendee(x, 'optional'))];
  const remove = a.remove_attendees ?? [];
  if (!Object.keys(fields).length && !add.length && !remove.length) throw new Error('Nothing to change: give at least one thing to change.');
  return { fields, add, remove };
}

const RESPONSES = { accept: 'accept', tentative: 'tentativelyAccept', decline: 'decline' } as const;

export const tools: ToolDef[] = [
  defineTool({
    name: 'calendar_list_events',
    description: 'List your calendar events between two times (recurring events are expanded), soonest first.',
    group: 'calendar_read',
    shape: {
      start: when,
      end: when,
      timezone: tz,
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
        headers: inZone(a.timezone),
      });
      return r.value;
    },
  }),
  defineTool({
    name: 'calendar_get_event',
    description: 'Read one event in full: its time, place, notes (as text), organizer, attendees and how each has answered, and your own answer.',
    group: 'calendar_read',
    shape: { event_id: eventId, timezone: tz },
    handler: async (a, ctx) =>
      tidyEvent(
        await graph(authFor(ctx, 'calendar_read'), 'GET', `/me/events/${seg(a.event_id)}`, {
          query: { $select: `${SELECT},body` },
          headers: { Prefer: `outlook.timezone="${a.timezone}", outlook.body-content-type="text"` },
        }),
      ),
  }),
  defineTool({
    name: 'calendar_free_busy',
    description:
      'See when people (or rooms) are free or busy. Gives each one a string with one character per slot: 0 free (or working elsewhere), 1 tentative, 2 busy, 3 out of office, plus their working hours. Event details appear only where the other person lets you see them.',
    group: 'calendar_read',
    workOnly: true,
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
        headers: inZone(a.timezone),
      });
      return { legend: '0 free, 1 tentative, 2 busy, 3 out of office', slot_minutes: a.slot_minutes, schedules: r.value };
    },
  }),
  defineTool({
    name: 'calendar_create_event',
    description:
      'Create an event in your calendar. With attendees it is a meeting, and they get invitations as soon as it is created. online_meeting adds a Teams link. For an all-day event set all_day and give dates; end is then the last day.',
    group: 'calendar_write',
    write: true,
    shape: createShape,
    preview: async (a) => {
      const event = newEvent(a);
      const invited = [...(a.attendees ?? []), ...(a.optional_attendees ?? [])];
      return { event, invitations_go_to: invited.length ? invited : 'nobody: there are no attendees' };
    },
    handler: async (a, ctx) =>
      tidyEvent(await graph(authFor(ctx, 'calendar_write'), 'POST', '/me/events', { body: newEvent(a), headers: inZone(a.timezone) })),
  }),
  defineTool({
    name: 'calendar_update_event',
    description:
      'Change an event you organize: its subject, time, place, notes, Teams link, show-as or reminder, or add and take off attendees. Only what you give changes. Attendees get a meeting update. To answer someone else\'s invitation, use calendar_respond.',
    group: 'calendar_write',
    write: true,
    shape: updateShape,
    preview: async (a) => {
      const { fields, add, remove } = eventChanges(a as UpdateArgs);
      return {
        event_id: a.event_id,
        changes: fields,
        add_attendees: add.length ? add.map((x) => `${x.emailAddress.address} (${x.type})`) : undefined,
        remove_attendees: remove.length ? remove : undefined,
        note: 'If you organize this meeting, its attendees get an update.',
      };
    },
    handler: async (a, ctx) => {
      const auth = authFor(ctx, 'calendar_write');
      const { fields, add, remove } = eventChanges(a);
      const body: Record<string, unknown> = { ...fields };
      if (add.length || remove.length) {
        const current = await graph(auth, 'GET', `/me/events/${seg(a.event_id)}`, { query: { $select: 'attendees' } });
        const drop = new Set([...remove, ...add.map((x) => x.emailAddress.address)].map((x) => x.toLowerCase()));
        const kept = (current.attendees ?? [])
          .filter((x: any) => !drop.has(String(x.emailAddress?.address ?? '').toLowerCase()))
          .map((x: any) => ({ emailAddress: { address: x.emailAddress?.address, name: x.emailAddress?.name }, type: x.type }));
        body.attendees = [...kept, ...add];
      }
      return tidyEvent(await graph(auth, 'PATCH', `/me/events/${seg(a.event_id)}`, { body, headers: inZone(a.timezone) }));
    },
  }),
  defineTool({
    name: 'calendar_respond',
    description:
      'Answer a meeting invitation: accept, tentative or decline, with an optional note to the organizer. Declining usually takes the meeting off your calendar.',
    group: 'calendar_write',
    write: true,
    shape: {
      event_id: eventId,
      response: z.enum(['accept', 'tentative', 'decline']),
      comment: z.string().optional().describe('A note to the organizer.'),
      send_response: z.boolean().default(true).describe('Send your answer to the organizer. false answers without telling them.'),
    },
    preview: async (a) => ({
      event_id: a.event_id,
      response: a.response,
      comment: a.comment,
      organizer_is_told: a.send_response,
    }),
    handler: async (a, ctx) => {
      await graph(authFor(ctx, 'calendar_write'), 'POST', `/me/events/${seg(a.event_id)}/${RESPONSES[a.response]}`, {
        body: { comment: a.comment, sendResponse: a.send_response },
      });
      return { done: true, event_id: a.event_id, response: a.response, organizer_told: a.send_response };
    },
  }),
];
